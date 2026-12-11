"""
DCE MODEL EXAMPLE - Grade 2, Term 4 Week 9: Four Operations and Worded
Problems. Shared pieces for `_dce2_s1` .. `_dce2_s5b`.

Same topics as the Grade 2 planner the team supplied (choose the operation,
two-step problems, the Party Planner, Legs on the Farm, games day), rebuilt on
the CATCH template in the DCE learning model order so every row of the
planner review is met.

Year 2 levels: Level 1 is the floor (Enabler, scaffolds, re-teach), Level 2
the core, Level 3 the ceiling (Extension).

Early-years set-out (as the Years 1-2 Introduction to Slides and Fluency deck
teaches it): no vertical algorithms. Every operation is drawn, then written -
sticks for tens, dots for ones, crossing out for take away, rows for arrays,
rings for equal groups. Say "rename", never "carry".
"""

import copy

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

import _catch_frames as F
import _catch_lib as L
import _frac_vis as V
import _intro_lib as I
import _wp_vis as W
from _catch_lib import (BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape,
                        capture, click_note, click_reveal, notes, step_chip,
                        textbox, white_slide)

PURPLE = RGBColor(0x6B, 0x4F, 0x9E)
TEAL = RGBColor(0x1B, 0x8A, 0x8F)
GREY = RGBColor(0x9A, 0x9A, 0x9A)
PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
GREEN_BAND = RGBColor(0x46, 0x99, 0x47)
ORANGE_BAND = ORANGE
BLUE_BAND = BLUE

TERM_LINE = "Discovery     Week 9, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 5 - Four Operations (DCE model)"

# --------------------------------------------------------------------------------------
# Curriculum and weekly overview
# --------------------------------------------------------------------------------------

CURRICULUM = [
    ("Level 1 (floor)", [
        "use mathematical modelling to solve practical problems involving equal "
        "sharing and grouping; represent the situations with diagrams, physical and "
        "virtual materials, and use calculation strategies to solve the problem "
        "(VC2M1N06)",
    ], [
        "I can share a collection into equal groups to find how many.",
        "I can use materials or pictures to solve equal group problems.",
    ]),
    ("Level 2 (core)", [
        "add and subtract one- and two-digit numbers, representing problems using "
        "number sentences, and use a variety of calculation strategies (VC2M2N04)",
        "multiply and divide by one-digit numbers using repeated addition, equal "
        "grouping, arrays and partitioning to support a variety of calculation "
        "strategies (VC2M2N05)",
        "use mathematical modelling to solve practical problems involving additive "
        "and multiplicative situations, including money transactions; represent "
        "situations and choose calculation strategies; interpret and communicate "
        "solutions in terms of the context (VC2M2N06)",
        "recall and demonstrate proficiency with multiplication facts for twos; "
        "extend and apply facts to develop the related division facts using doubling "
        "and halving (VC2M2A03)",
        "apply repetition in arithmetic operations, including multiplication as "
        "repeated addition and division as repeated subtraction (VC2M2A04)",
    ], [
        "I can choose add, take away, multiply or divide from the story.",
        "I can use equal groups, arrays and repeated addition to multiply.",
        "I can solve a problem in two steps and check my answer.",
        "I can use doubling and halving for the 2s facts.",
    ]),
    ("Level 3 (ceiling)", [
        "multiply and divide one- and two-digit numbers, representing problems "
        "using number sentences, diagrams and arrays, and using a variety of "
        "calculation strategies (VC2M3N05)",
        "use mathematical modelling to solve practical problems involving additive "
        "and multiplicative situations, including financial contexts; formulate "
        "problems using number sentences and choose calculation strategies, using "
        "digital tools where appropriate; interpret and communicate solutions in "
        "terms of the situation (VC2M3N08)",
        "recall and demonstrate proficiency with multiplication facts for 3, 4, 5 "
        "and 10; extend and apply facts to develop the related division facts "
        "(VC2M3A03)",
    ], [
        "I can tell when to multiply or divide in a problem.",
        "I can show multiplying and dividing with arrays and number sentences.",
        "I can recall the 3, 4, 5 and 10 facts.",
    ]),
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week, Levels 1 to 3,",
    "copied from the Grade 2 planner. Row 3 is the matching I can progression.",
    "Level 2 carries the I Do, We Do, hinge and Core questions.",
    "Level 1 is the floor: the Enabler on Your Turn, the Enabling Scaffolds and",
    "every re-teach slide.",
    "Level 3 is the ceiling: the 3, 4, 5 and 10 facts and multi-step money",
    "problems appear only in the Extension tables and sheets.",
    "VC2M2N04 was added so the addition and subtraction fluency and the add and",
    "take away stories trace to a descriptor - check its wording against VCAA.",
]

SHEETS = {
    1: "Scaffold\nCore Template\nExtension\nAnswer Key",
    2: "Scaffold\nExtension\nAnswer Key",
    3: "Scaffold\nExtension\nAnswer Key",
    4: "Scaffold\nCore Template\nExtension\nAnswer Key",
    5: "Scaffold\nGame Boards\nExtension\nAnswer Key",
}

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4", "Session 5"],
    ["DAILY REVIEW",
     "Division: sharing equally",
     "Division: equal groups",
     "Time: o'clock, half past, quarter past and to",
     "Time: the calendar",
     "2D shapes"],
    ["FLUENCY (fixed)",
     "Addition: tens and ones, renaming",
     "Subtraction: tens and ones, renaming",
     "Multiplication: arrays (rows of)",
     "Division: equal groups",
     "Speedy Number Facts (timed, 30): + and - facts"],
    ["LESSON FOCUS",
     "Choose the operation from the story",
     "Two-step worded problems",
     "The Party Planner: use all four operations",
     "Legs on the Farm: find all the answers",
     "Games: Array Capture, Groups Of, Beat the Teacher"],
    ["RESOURCES"] + [SHEETS[n] for n in range(1, 6)],
]

TITLE_NOTES = [
    "SAY:",
    "- Five maths sessions this week: add, take away, multiply and divide.",
    "- Every day we read a story and work out what is happening.",
    "",
    "DO:",
    "- Whiteboards, scrapbooks and counters every session.",
    "",
    "TEACHER NOTES:",
    "DCE MODEL EXAMPLE: the Grade 2 Week 9 planner rebuilt on the CATCH template.",
    "Every session runs Review, Fluency, Launch 'I Do', Hinge, Explore 'We Do',",
    "Hinge, Summarise 'You Do' - the order on hidden slide 4.",
    "Sessions 1 to 4 are explicit teaching with hands-on materials and",
    "problem solving. Session 5 is the Friday option Games: three games taught",
    "in the I Do and We Do, then played in the You Do (Apply).",
    "Fluency is fixed by session: addition, subtraction, multiplication,",
    "division, then timed Speedy Number Facts (Week 9 is odd: + and - facts).",
    "Early-years set-out: draw it, then write it. Say rename, never carry.",
    "Your Turn runs off three slides and the scrapbook. Every session has an",
    "Enabling Scaffold, an Extension and an Answer Key; Sessions 1 and 4 also",
    "have a Core Template (the problem-solving frame and the farm table).",
    "",
    "DECISION POINTS each session: Hinge 1 (before the We Do), Hinge 2 (before",
    "Your Turn) and the Exit Ticket (before the next session).",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump to that lesson.",
    "Session 1 teaches choosing the operation from what the story is doing.",
    "Session 2 chains two steps. Sessions 3 and 4 are explicit problem-solving",
    "lessons (plan with all four operations; be organised to find every",
    "answer). Session 5 plays games that use the week's maths.",
]


def _drop_last_column(prs):
    """Grade 2 has three levels; the template table has four columns."""
    slide = prs.slides[1]
    graphic = next(s for s in slide.shapes if s.has_table)
    table = graphic.table
    total = sum(c.width for c in table.columns)
    grid = table._tbl.tblGrid
    grid.remove(grid[3])
    for row in table._tbl.tr_lst:
        row.remove(row.tc_lst[3])
    weights = [0.85, 1.35, 1.20]
    for column, weight in zip(table.columns, weights):
        column.width = int(total * weight / sum(weights))


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM + [("", [""], [""])], CURRICULUM_NOTES,
                       desc_size=8)
    _drop_last_column(prs)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 5, OVERVIEW_NOTES,
                     focus_row_height=1.25)


# --------------------------------------------------------------------------------------
# Resources and the session wrapper
# --------------------------------------------------------------------------------------

CORE_TEMPLATE = {1, 4}


def resource_links(key):
    """key: 1-5 for Sessions 1-5 (Option 1), "5b" for Option 2."""
    if key == "5b":
        base = "Resources/Session 5 %s.pdf"
        return (base % "Enabling Scaffold",
                [("Game Boards", base % "Game Boards"),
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
        "- For the Explore you need your whiteboard and counters.",
        "",
        "DO:",
        "- Your Turn runs off three slides and the scrapbook. Printing is optional.",
        "- Enabling Scaffold (two to a page): the Enabler questions with the",
        "  pictures drawn; it ends on a Core-style question.",
    ]
    if key in CORE_TEMPLATE:
        lines += ["- Core Template: the frame students fill in for the Core",
                  "  questions (no questions on it - they stay on the slide)."]
    if key == "5b":
        lines += ["- Game Boards: print one per pair for the games."]
    lines += ["- Extension (two to a page) for early finishers. Click the links",
              "  to open them."]
    return lines


def session(prs, cfg):
    key = cfg["resource_key"]
    href, extra = resource_links(key)
    return F.session_dce(prs, dict(
        cfg, practice_href=href, explore_links=extra, fluency_level="2",
        explore_label="Enabling Scaffold", explore_notes=explore_notes(key)))


def summarise(title, materials, steps):
    return dict(title=title, materials=materials, steps=steps, notes=[
        "SAY:",
        "- Summarise: your turn. Read the three steps with me. Everyone,",
        "  together, on three.",
        "- Start with the green Enabler. Move to yellow when green is done.",
        "",
        "DO:",
        "- Point to the Our Week questions: we ask them for every problem.",
        "",
        "TEACHER NOTES:",
        "Summarise 'You Do' in the DCE learning model: about 15 to 20 minutes",
        "with the exit ticket and reflection. The same First / Next / Then is on",
        "the Your Turn slide.",
    ])


# --------------------------------------------------------------------------------------
# Our Week - one card per session, shown every session
# --------------------------------------------------------------------------------------

CARDS = ["Choose the operation", "Two steps", "Party planner", "Find all the answers",
         "Games day"]
QUESTIONS = ["What is happening?", "Which operation?", "Draw it.", "Write it.",
             "Check it."]
Q_FILL = (TEAL, ORANGE, BLUE, PURPLE, GREEN_BAND)

TODAY = {
    1: "choose the operation from what the story is doing",
    2: "solve a problem in two steps",
    3: "plan a party with all four operations",
    4: "be organised to find every answer",
    5: "use the week's maths to play games",
}


def question_strip(sl, x, y, w, h=0.58, size=17, gap=0.12):
    chip_w = (w - gap * 4) / 5.0
    made = []
    for index, text in enumerate(QUESTIONS):
        cx = x + index * (chip_w + gap)
        box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx, y, chip_w, h)
        box.fill.solid()
        box.fill.fore_color.rgb = Q_FILL[index]
        box.line.fill.background()
        made += [box, textbox(sl, cx + 0.04, y, chip_w - 0.08, h, text, size=size,
                              bold=True, color=WHITE, align=PP_ALIGN.CENTER,
                              anchor=MSO_ANCHOR.MIDDLE)]
    return made


def _card_picture(sl, index, x, y):
    if index == 0:
        made = []
        for i, sym in enumerate(("+", "-", "x", "÷")):
            made += op_chip(sl, x + 0.05 + i * 0.47, y + 0.30, sym, 0.42)
        return made
    if index == 1:
        return (op_chip(sl, x + 0.10, y + 0.30, "1", 0.50, fill=ORANGE)
                + [W._rect(sl, x + 0.70, y + 0.50, 0.40, 0.08, CHALK, line=None)]
                + op_chip(sl, x + 1.20, y + 0.30, "2", 0.50, fill=BLUE))
    if index == 2:
        return [s for g in W.circles(sl, x + 0.05, y + 0.20, 3, 2, d=0.55, dot=0.13,
                                     gap=0.08) for s in g]
    if index == 3:
        return grid_rows(sl, x + 0.10, y + 0.10, ["cows", "hens"], ["0", "1", "2"],
                         w=1.70, size=10)
    return [s for row in __import__("_alg_vis").array(sl, x + 0.35, y + 0.15, 3, 4,
                                                      dot=0.20, gap=0.08)
            for s in row]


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

        return [capture(sl, cards),
                capture(sl, lambda: question_strip(sl, 0.55, 5.90, 12.20))]

    return built(
        prs, "Our Week: Four Operations", "teacher", draw,
        [
            "SAY:",
            "- This week has five maths sessions about stories with numbers.",
            "- Today is the card with the blue border: %s." % today,
            "- For every story we ask the same five questions.",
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
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done.",
        ],
        prompt="Five sessions this week. Today is the blue one.")


# --------------------------------------------------------------------------------------
# Drawing helpers
# --------------------------------------------------------------------------------------

def op_chip(sl, x, y, text, d=0.60, fill=CHALK, size=None):
    box = add_shape(sl, MSO_SHAPE.OVAL, x, y, d, d)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.fill.background()
    return [box, textbox(sl, x, y, d, d, text, size=size or int(d * 40), bold=True,
                         color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                         wrap=False)]


def tens_ones(sl, x, y, tens, ones, unit=0.30, crossed_tens=0, crossed_ones=0,
              colour=BLUE):
    """Tens as purple sticks, ones as dots (two rows of up to 5).
    Returns dict(tens=[...], ones=[...], cross=[...])."""
    out = {"tens": [], "ones": [], "cross": []}
    for i in range(tens):
        s = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * unit * 0.85, y,
                      unit * 0.32, unit * 3.0)
        s.fill.solid()
        s.fill.fore_color.rgb = PURPLE
        s.line.fill.background()
        out["tens"].append(s)
    ox = x + tens * unit * 0.85 + (0.20 if tens else 0.0)
    for i in range(ones):
        col, row = i % 5, i // 5
        d = add_shape(sl, MSO_SHAPE.OVAL, ox + col * unit * 0.95,
                      y + row * unit * 1.05, unit * 0.75, unit * 0.75)
        d.fill.solid()
        d.fill.fore_color.rgb = colour
        d.line.fill.background()
        out["ones"].append(d)
    return out


def tens_ones_w(tens, ones, unit=0.30):
    return tens * unit * 0.85 + (0.20 if tens else 0.0) + min(ones, 5) * unit * 0.95


def _stroke(sl, x1, y1, x2, y2, colour=RED, width=2.5):
    from pptx.enum.shapes import MSO_CONNECTOR
    conn = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                   Inches(x2), Inches(y2))
    conn.line.color.rgb = colour
    conn.line.width = Pt(width)
    return conn


def strike(sl, shapes, colour=RED):
    out = []
    for shape in shapes:
        x, y = shape.left / 914400.0, shape.top / 914400.0
        w, h = shape.width / 914400.0, shape.height / 914400.0
        out.append(_stroke(sl, x - 0.05, y + h + 0.05, x + w + 0.05, y - 0.05, colour))
    return out


def ring_around(sl, shapes, colour=GREEN, pad=0.08):
    left = min(s.left for s in shapes) / 914400.0 - pad
    top = min(s.top for s in shapes) / 914400.0 - pad
    right = max(s.left + s.width for s in shapes) / 914400.0 + pad
    bottom = max(s.top + s.height for s in shapes) / 914400.0 + pad
    band = add_shape(sl, MSO_SHAPE.OVAL, left, top, right - left, bottom - top)
    band.fill.background()
    band.line.color.rgb = colour
    band.line.width = Pt(2.5)
    return band


def groups(sl, x, y, n, per, d=0.95, dot=0.16, gap=0.18, colour=ORANGE):
    """n circles (plates) with `per` dots each (0 = empty plates to deal onto);
    one shape list per circle."""
    if per == 0:
        return [[W._rect(sl, x + g * (d + gap), y, d, d, WHITE, line=CHALK,
                         line_w=1.5, kind=MSO_SHAPE.OVAL)] for g in range(n)]
    return W.circles(sl, x, y, n, per, d=d, dot=dot, gap=gap, colour=colour)


def array(sl, x, y, rows, cols, dot=0.30, gap=0.10, colour=ORANGE):
    import _alg_vis as AL
    return AL.array(sl, x, y, rows, cols, dot=dot, gap=gap, colour=colour)


def grid_rows(sl, x, y, heads, rows, w=4.0, size=16, row_h=None, head_fill=CHALK):
    """A small table: `heads` across the top, `rows` underneath (each a string
    for the first column only, or a list of cells). Returns the shapes."""
    made = []
    cols = len(heads)
    cw = w / float(cols)
    rh = row_h or size * 0.026
    for c, text in enumerate(heads):
        made.append(W._rect(sl, x + c * cw, y, cw, rh, head_fill, line=CHALK,
                            line_w=1.0))
        made.append(textbox(sl, x + c * cw, y, cw, rh, text, size=size, bold=True,
                            color=WHITE, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
    for r, row in enumerate(rows):
        cells = row if isinstance(row, list) else [row] + [""] * (cols - 1)
        for c, text in enumerate(cells):
            made.append(W._rect(sl, x + c * cw, y + (r + 1) * rh, cw, rh, WHITE,
                                line=CHALK, line_w=1.0))
            if text:
                made.append(textbox(sl, x + c * cw, y + (r + 1) * rh, cw, rh, text,
                                    size=size, bold=c == 0, color=BLACK,
                                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return made


def story_card(sl, text, y=1.48, h=0.70, size=20):
    box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.60, y, 12.15, h)
    box.fill.solid()
    box.fill.fore_color.rgb = WHITE
    box.line.color.rgb = TEAL
    box.line.width = Pt(2.0)
    return [box, textbox(sl, 0.75, y, 11.85, h, text, size=size, bold=True,
                         color=BLACK, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE)]


def step_line(sl, x, y, number, text, w=5.40, size=18):
    return [step_chip(sl, x, y, "Step %d" % number),
            textbox(sl, x + 1.45, y - 0.03, w, 0.80, text, size=size, color=BLACK)]


def animal(sl, x, y, kind, scale=1.0):
    """A hen (2 legs) or cow (4 legs) drawn from shapes, with its name."""
    legs = 2 if kind == "hen" else 4
    fill = RGBColor(0xE8, 0x9F, 0x3C) if kind == "hen" else RGBColor(0x8C, 0x6A, 0x4F)
    w, h = 0.90 * scale, 0.50 * scale
    body = add_shape(sl, MSO_SHAPE.OVAL, x, y, w, h)
    body.fill.solid()
    body.fill.fore_color.rgb = fill
    body.line.color.rgb = CHALK
    head = add_shape(sl, MSO_SHAPE.OVAL, x + w * 0.80, y - h * 0.35, h * 0.62,
                     h * 0.62)
    head.fill.solid()
    head.fill.fore_color.rgb = fill
    head.line.color.rgb = CHALK
    made = [body, head]
    for i in range(legs):
        lx = x + w * (0.25 + 0.5 * i / max(legs - 1, 1))
        made.append(_stroke(sl, lx, y + h * 0.85, lx, y + h + 0.30 * scale, CHALK,
                            2.5))
    made.append(textbox(sl, x - 0.15, y + h + 0.32 * scale, w + 0.30, 0.30, kind,
                        size=int(13 * scale), bold=True, color=CHALK,
                        align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Slide frames
# --------------------------------------------------------------------------------------

def built(prs, title, icon_name, draw, note_lines, prompt=None, prompt_size=21):
    return F.built(prs, title, icon_name, draw, note_lines, prompt=prompt,
                   prompt_size=prompt_size)


def hinge(prs, question, prompt, options, draw_reveal, banner, misc_heading,
          misc_body, sc, stem, correct, count_wrong, teacher=None, draw_base=None,
          option_y=None, option_size=24):
    """A four-option hinge. draw_reveal(sl, centres) returns the shapes of the
    visual explanation (click 1); the answer banner is click 2; the frame adds
    the misconception as click 3."""
    letters = "ABCD"

    def draw(sl):
        y = option_y or (2.12 if prompt else 1.62)
        centres = W.option_row(sl, list(zip(letters, options)), y=y, h=0.80,
                               size=option_size)
        if draw_base:
            draw_base(sl)
        index = letters.index(correct)
        return [
            capture(sl, lambda: [W.ring(sl, centres[index][0], centres[index][1],
                                        3.00, 1.00)] + list(draw_reveal(sl) or [])),
            capture(sl, lambda: V.answer_banner(sl, 0.95, banner[1], 11.45,
                                                banner[0], size=22, h=0.60)),
        ]

    lines = [
        "SAY:",
        "- %s" % question,
        "- Write A, B, C or D. Write it... chin it... show me.",
        "",
        "DO:",
        "- Scan every board before you click. Count the %s." % count_wrong,
        "",
        "CLICK 1 - the correct option and the picture that shows why.",
        "CLICK 2 - the answer and why.",
        "",
        "CFU CHECKPOINT:",
        "About 80 percent or more choose %s - move on." % correct,
        "Fewer than that - teach the re-teach slide next.",
        "",
        "SC CHECK: That was success criterion %d. Thumbs up, sideways or down." % sc,
        "COLD CALL: ask a non-volunteer who chose %s: How do you know? Then the"
        % correct,
        "class: Do you agree? Add one thing.",
        "STEM: %s" % stem,
    ]
    if teacher:
        lines += ["", "TEACHER NOTES:"] + teacher
    return F.hinge(prs, question, prompt, draw, misc_heading, misc_body, lines)


def reteach(prs, title, intro, draw, say, do):
    return F.reteach(prs, title, intro, draw,
                     ["SAY:"] + ["- " + s for s in say] + ["", "DO:"]
                     + ["- " + d for d in do])


def ascii_note(text):
    """Slide-face maths symbols spelled out for the (ASCII-only) notes."""
    for sym, word in (("°", " degrees"), ("²", " squared"), ("÷", "divided by"),
                      ("×", "x"), ("−", "-")):
        text = text.replace(sym, word)
    return text


def review(prs, title, prompt, items, review_of, watch, columns=2, size=24,
           routine="Write it... chin it... show me."):
    """Daily Review: answers one click each. items: dicts q, a, optional draw."""
    lines = [
        "SAY:",
        "- Daily Review. %s" % review_of,
        "- %s" % routine,
        "",
        "DO:",
        "- About 40 seconds per question, then reveal.",
        "",
    ]
    for i, spec in enumerate(items):
        lines.append("CLICK %d - %s." % (i + 1, ascii_note(spec["a"])))
    lines += ["", "TEACHER NOTES:",
              "Spaced retrieval, pitched at the floor level so every student can",
              "attempt every item. Keep it brisk - about 5 minutes with the Do Now.",
              "", "WATCH FOR:"] + ["- " + w for w in watch]
    return F.review_slide(prs, title, prompt, items, lines, question_size=size,
                          answer_size=size, columns=columns)


def do_now(prs, title, items, note_lines):
    from _cd_common import do_now as _do_now
    return _do_now(prs, title, items, note_lines)


def vocab(prs, word, definition, example_lines, nonexample_lines, example_draw,
          nonexample_draw, say, ask):
    return F.vocab_card(prs, word, definition, example_lines, nonexample_lines,
                        example_draw=example_draw, nonexample_draw=nonexample_draw,
                        note_lines=["SAY:", "- %s. Say it with me." % word]
                        + ["- " + s for s in say]
                        + ["", "DO:", "- " + ask])


def exit_notes(q1, q2, answers, sort1, sort2):
    return [
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: %s Question 2: %s" % (q1, q2),
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: %s" % answers,
        "",
        "SORT THE BOARDS:",
        "- Question 1 wrong: %s" % sort1,
        "- Question 2 wrong: %s" % sort2,
    ]


def reflect_notes(next_line):
    return [
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: what was tricky today? What will you",
        "  do next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Metacognition close: planning (what is happening?), monitoring (does",
        "my answer make sense?), evaluating (what will I do next time?).",
        next_line,
    ]


def li_notes(level1, level2, level3):
    return [
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is %s, in reach for everyone. Criterion 2 is %s." % (level1,
                                                                          level2),
        "Criterion 3 is %s." % level3,
    ]


# --------------------------------------------------------------------------------------
# Number Fluency - draw it, then write it, on WHITEBOARDS (Years 1-2: all
# fluency is on whiteboards, never in a book)
# --------------------------------------------------------------------------------------

FLUENCY_NOTE = {
    "Addition": [
        "SAY:",
        "- Number fluency: addition. Draw it, then write it.",
        "- A stick for each ten, a dot for each one.",
        "- When we have 10 ones we RENAME them: 10 ones become 1 ten stick.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Say rename, never carry.",
    ],
    "Subtraction": [
        "SAY:",
        "- Number fluency: subtraction. Draw it, cross out, then write it.",
        "- Not enough ones to take away? RENAME a ten: 1 ten becomes 10 ones.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Say rename, never borrow.",
    ],
    "Multiplication": [
        "SAY:",
        "- Number fluency: multiplication. Rows of: arrays.",
        "- Same number in every row. Count by the row.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Arrays have no renaming; the skip count is the point.",
    ],
    "Division": [
        "SAY:",
        "- Number fluency: division. Draw the dots, ring equal groups, count the",
        "  rings.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Check by multiplying: 3 rings of 4 is 12.",
    ],
}


def fluency_trio(op):
    """Returns a fluency_fn for F.session_dce: model, turn, practice."""
    def run(prs, focus, model, turn, practice):
        L.divider_fluency(prs, focus, FLUENCY_NOTE[op])
        I.model_slide(prs, model["title"], model["steps"], model["notes"],
                      base=model.get("base", ()), response="teacher",
                      paper="whiteboard")
        I.model_slide(prs, turn["title"], turn["steps"], turn["notes"],
                      base=turn.get("base", ()), response="whiteboard",
                      paper="whiteboard")
        practice_slide(prs, **practice)
    return run


def practice_slide(prs, title, worked_steps, caption, hints, questions, note_lines,
                   instruction="Draw it, then write it on your whiteboard. Show me "
                               "after each one.",
                   footer="Draw it first. Then write the number sentence.",
                   paper="whiteboard"):
    """Worked example on a mini whiteboard plus six graded questions, answers one
    click each."""
    sl = white_slide(prs, title, icon_name="whiteboard")

    def draw_worked(sl_, px, py):
        page = I.GridBook(sl_, px + 0.30, py + 0.05, 11, 6, 0.40, paper)
        for _, _, items in worked_steps:
            page.draw(items)
        textbox(sl_, px + 0.22, py + 2.55, 4.60, 0.46, caption, size=22, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl_, px + 0.22, py + 3.05, 4.60, 1.30, hints, size=15, color=CHALK,
                space_after=4)

    L.worked_panel(sl, 0.55, 1.45, 5.05, 5.25, "Worked example - copy this method",
                   draw_worked)
    textbox(sl, 5.90, 1.52, 6.90, 0.80, instruction, size=18, bold=True,
            color=CHALK)
    reveal = []
    for index, (prompt, answer) in enumerate(questions):
        cx = 5.90 + (index % 2) * 3.55
        cy = 2.44 + (index // 2) * 1.42
        V.panel(sl, cx, cy, 3.35, 1.26)
        textbox(sl, cx + 0.16, cy + 0.16, 3.05, 0.46, "%d.   %s" % (index + 1, prompt),
                size=21, bold=True, color=BLACK)
        reveal.append(capture(sl, lambda cx=cx, cy=cy, answer=answer: textbox(
            sl, cx + 0.16, cy + 0.70, 3.00, 0.48, answer, size=24, bold=True,
            color=GREEN)))
    textbox(sl, 5.90, 6.72, 6.90, 0.46, footer, size=17, color=CHALK)
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def quick_facts_fn(prs, focus, model, turn, practice):
    F.quick_facts_fluency(prs, focus, **model)


SPEEDY_TEN_NOTE = [
    "SAY:",
    "- Speedy Number Facts. 10 questions on your whiteboard, answers only, as",
    "  fast as you can.",
    "",
    "DO:",
    "- Whiteboards wiped clean. Answers 1 to 5 down the left, 6 to 10 down the",
    "  right. Stopwatch counting UP on the board, 2:00 cap.",
    "",
    "TEACHER NOTES:",
    "Years 1-2 do all fluency on whiteboards, so Speedy Number Facts is 10 facts",
    "that fit a mini whiteboard. Nothing is recorded: scan the boards for the",
    "facts to re-teach.",
]


def speedy_ten_fn(prs, focus, model, turn, practice):
    """Grade 1 and 2: 10 timed facts on whiteboards (model["facts"] has 10)."""
    L.divider_fluency(prs, focus, SPEEDY_TEN_NOTE)
    I.speedy_ten(prs, model["title"], model["facts"], model["note_lines"])


def dots_row(row, first, last, color=None):
    return [("dot", row, c) + ((color,) if color else ()) for c in range(first, last + 1)]


def margins(title):
    """Fluency is on a whiteboard: no margin, date or title (title kept so the
    session files read the same)."""
    return []
