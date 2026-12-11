"""
DCE MODEL EXAMPLE - Grade 1 (Discovery 1), Term 4 Week 9: the four operations.
Shared pieces for `_dce1_s1` .. `_dce1_s5`.

The same week the Discovery 1 team planned (counting on, counting back, equal
groups, sharing equally, game day) rebuilt on the CATCH template in the DCE
Maths Instructional Model order, with the fixes from the Grade 1 planner
review (10 Dec 2026): Our Week, Do Now, one-slide Your Turn, Optional Reteach,
find-the-mistake exit items, a modelled fluency trio, timed Speedy Number
Facts, step-by-step I Do, faded We Do, the misconception on every CFU, and
notes that match their slides.

Year 1 levels: Foundation is the floor (Enabler, scaffolds, re-teach), Year 1
the core, Year 2 the ceiling (Extension). The Discovery 1 notes style is kept:
an answer line, the full whiteboard cue, an 80% proceed / pivot rule, and the
trap with its fix.

The week's anchor question: Is it joining, taking away, equal groups or
sharing? Show it, then write it.
"""

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Pt

import _catch_frames as F
import _catch_lib as L
import _dce2 as G2
import _frac_vis as V
import _intro_lib as I
from _catch_lib import (BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape,
                        capture, textbox)

# The Grade 2 module already carries every early-years helper this week needs.
PURPLE, TEAL, GREY, PALE_BLUE = G2.PURPLE, G2.TEAL, G2.GREY, G2.PALE_BLUE
GREEN_BAND = G2.GREEN_BAND
op_chip, groups, strike, ring_around = G2.op_chip, G2.groups, G2.strike, G2.ring_around
story_card, step_line, grid_rows, array = (G2.story_card, G2.step_line, G2.grid_rows,
                                           G2.array)
built, hinge, reteach, review, do_now, vocab = (G2.built, G2.hinge, G2.reteach,
                                                G2.review, G2.do_now, G2.vocab)
exit_notes, reflect_notes, li_notes = G2.exit_notes, G2.reflect_notes, G2.li_notes
practice_slide, quick_facts_fn, dots_row = (G2.practice_slide, G2.quick_facts_fn,
                                            G2.dots_row)
speedy_ten_fn = G2.speedy_ten_fn
MSO_ANCHOR = MSO_ANCHOR

TERM_LINE = "Discovery 1     Week 9, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 5 - The Four Operations (DCE model)"

# --------------------------------------------------------------------------------------
# Curriculum and weekly overview (the Discovery 1 planner's own table, verbatim)
# --------------------------------------------------------------------------------------

CURRICULUM = [
    ("Foundation (floor)", [
        "represent practical situations, including simple financial situations, "
        "involving addition, subtraction and quantification with physical and "
        "virtual materials and use counting or subitising strategies (VC2MFN05)",
        "represent practical situations that involve equal sharing and grouping with "
        "physical and virtual materials and use counting or subitising strategies "
        "(VC2MFN06)",
    ], [
        "I can join and take away small collections to 10 and count how many.",
        "I can share a small collection fairly by dealing out.",
        "I can name circles, triangles and squares.",
    ]),
    ("Year 1 (core)", [
        "add and subtract numbers within 20, using physical and virtual materials, "
        "part-part-whole knowledge to 10 and a variety of calculation strategies "
        "(VC2M1N04)",
        "use mathematical modelling to solve practical problems involving equal "
        "sharing and grouping; represent the situations with diagrams, physical and "
        "virtual materials, and use calculation strategies to solve the problem "
        "(VC2M1N06)",
        "recognise, continue and create pattern sequences, with numbers, symbols, "
        "shapes and objects including Australian coins, formed by skip counting, "
        "initially by twos, fives and tens (VC2M1A01)",
        "make, compare and classify familiar shapes; recognise familiar shapes and "
        "objects in the environment, identifying the similarities and differences "
        "between them (VC2M1SP01)",
        "acquire and record data for categorical variables in various ways including "
        "using digital tools, objects, images, drawings, lists, tally marks and "
        "symbols (VC2M1ST01)",
    ], [
        "Addition - I can add numbers to 30 by counting on from the bigger number.",
        "Subtraction - I can take away numbers within 30 by counting back.",
        "Multiplication - I can make equal groups and skip count by 2s, 5s or 10s "
        "to find the total.",
        "Division - I can share a collection equally between 2 to 5 and say how many "
        "each one gets.",
        "Data - I can read a tally graph and compare the results.",
        "Shape - I can name and describe 2D shapes by their sides and corners.",
    ]),
    ("Year 2 (ceiling)", [
        "add and subtract one- and two-digit numbers, represent problems using number "
        "sentences and solve using part-part-whole reasoning and a variety of "
        "calculation strategies (VC2M2N04)",
        "multiply and divide by one-digit numbers using repeated addition, equal "
        "grouping, arrays and partitioning to support a variety of calculation "
        "strategies (VC2M2N05)",
        "recognise and read the time represented on an analog clock to the hour, "
        "half-hour and quarter hour (VC2M2M04)",
    ], [
        "Add and subtract - I can add and subtract two-digit numbers.",
        "Multiply and divide - I can use arrays and repeated addition.",
        "Time - I can read o'clock, half past and quarter times.",
        "Shape - I can tell if a shape is regular or irregular.",
    ]),
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week, copied from the",
    "Discovery 1 planner. Row 3 is the matching I can progression.",
    "Year 1 carries the I Do, We Do, CFU and Core questions.",
    "Foundation is the floor: the Enabler on Your Turn, the Enabling Scaffolds",
    "and every re-teach slide.",
    "Year 2 is the ceiling: adding and taking away past 20 with tens and ones,",
    "and missing numbers, appear only in the Extension tables and sheets.",
    "The o'clock and half past Daily Review traces to VC2M2M04 (Year 2) as the",
    "planner shows it - check the Year 1 time descriptor against VCAA.",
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
    ["DAILY REVIEW", "O'clock times", "Half past times", "Tally graphs",
     "2D shapes", "Regular and irregular polygons"],
    ["FLUENCY (fixed)",
     "Addition: make ten, doubles, tens and ones",
     "Subtraction: back to ten, tens and ones",
     "Multiplication: arrays and groups",
     "Division: sharing and halving",
     "Speedy Number Facts (timed, 30): + and - facts"],
    ["LESSON FOCUS",
     "Addition: counting on",
     "Subtraction: counting back",
     "Multiplication: equal groups",
     "Division: sharing equally (The Doorbell Rang)",
     "Games: Which Way Is It? and Biggest Total Wins"],
    ["RESOURCES"] + [SHEETS[n] for n in range(1, 6)],
]

TITLE_NOTES = [
    "SAY:",
    "- Five maths sessions this week: adding, taking away, equal groups and",
    "  sharing.",
    "- Every story, we ask: is it joining, taking away, equal groups or sharing?",
    "",
    "DO:",
    "- Whiteboards, scrapbooks, number tracks and counters every session.",
    "",
    "TEACHER NOTES:",
    "DCE MODEL EXAMPLE: the Discovery 1 Week 9 planner rebuilt on the CATCH",
    "template, with every fix from the Grade 1 planner review. Every session runs",
    "Review, Fluency, I Do, CFU, We Do, CFU, You Do (Apply) - the order on",
    "slide 4 (the DCE Numeracy Learning Model).",
    "Sessions 1 to 4 are explicit teaching with hands-on materials. Session 5 is",
    "the Friday option Games: two games taught in the I Do and We Do, then",
    "played in the You Do (Apply). No rotation.",
    "Fluency is fixed by session: addition, subtraction, multiplication,",
    "division, then timed Speedy Number Facts (Week 9 is odd: + and - facts),",
    "from the Year 1 scope and sequence rows Y1-T4W9-S1 to S5.",
    "Draw it, then write it: dots, ten frames, number tracks and plates first.",
    "Your Turn runs off three slides and the scrapbook. Every session has an",
    "Enabling Scaffold, an Extension and an Answer Key; Sessions 1 and 4 also",
    "have a Core Template (the number track and the sharing mat); Session 5 has",
    "the Game Boards.",
    "",
    "DECISION POINTS each session: CFU 1 (before the We Do), CFU 2 (before Your",
    "Turn) and the Exit Ticket (before the next session).",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump to that lesson.",
    "Session 1 counts on from the bigger number. Session 2 counts back.",
    "Session 3 makes equal groups and skip counts. Session 4 shares equally.",
    "Session 5 plays two games that use all four ways.",
]


def _drop_last_column(prs):
    """Grade 1 has three levels; the template table has four columns."""
    slide = prs.slides[1]
    table = next(s for s in slide.shapes if s.has_table).table
    total = sum(c.width for c in table.columns)
    grid = table._tbl.tblGrid
    grid.remove(grid[3])
    for row in table._tbl.tr_lst:
        row.remove(row.tc_lst[3])
    for column, weight in zip(table.columns, [0.90, 1.45, 1.10]):
        column.width = int(total * weight / 3.45)


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM + [("", [""], [""])], CURRICULUM_NOTES,
                       desc_size=8)
    _drop_last_column(prs)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 5, OVERVIEW_NOTES, focus_row_height=1.25)


# --------------------------------------------------------------------------------------
# Resources and the session wrapper
# --------------------------------------------------------------------------------------

CORE_TEMPLATE = {1, 4}


def resource_links(key):
    base = "Resources/Session %d %%s.pdf" % key
    extra = []
    if key in CORE_TEMPLATE:
        extra.append(("Core Template", base % "Core Template"))
    if key == 5:
        extra.append(("Game Boards", base % "Game Boards"))
    extra += [("Extension", base % "Extension"), ("Answer Key", base % "Answer Key")]
    return base % "Enabling Scaffold", extra


def explore_notes(key):
    lines = [
        "SAY:",
        "- For the We Do you need your whiteboard and your number track.",
        "",
        "DO:",
        "- Your Turn runs off three slides and the scrapbook. Printing is optional.",
        "- Enabling Scaffold (two to a page): the Enabler questions with the",
        "  pictures drawn; it ends on a Core-style question.",
    ]
    if key == 1:
        lines += ["- Core Template: a 0 to 30 number track for each Core question."]
    if key == 4:
        lines += ["- Core Template: the sharing mat - plates to deal onto."]
    if key == 5:
        lines += ["- Game Boards: the Biggest Total Wins record sheet, one per pair."]
    lines += ["- Extension (two to a page) for early finishers. Click the links",
              "  to open them."]
    return lines


def session(prs, cfg):
    key = cfg["session"]
    href, extra = resource_links(key)
    return F.session_dce(prs, dict(
        cfg, practice_href=href, explore_links=extra, fluency_level="1",
        explore_label="Enabling Scaffold", explore_notes=explore_notes(key)))


def summarise(title, materials, steps):
    return dict(title=title, materials=materials, steps=steps, notes=[
        "SAY:",
        "- Your turn. Here is what you need. Read the three steps with me.",
        "  Everyone, together, on three.",
        "- Start with the green Enabler. Move to yellow when green is done.",
        "",
        "DO:",
        "- Point to each picture: collect it now.",
        "- Point to the Our Week question: is it joining, taking away, equal",
        "  groups or sharing?",
        "",
        "TEACHER NOTES:",
        "Summarise 'You Do' in the DCE learning model: about 15 to 20 minutes with",
        "the exit ticket and reflection. The same First / Next / Then is on the",
        "Your Turn slide.",
    ])


# --------------------------------------------------------------------------------------
# Our Week - one card per session, shown every session
# --------------------------------------------------------------------------------------

CARDS = ["Count on", "Count back", "Equal groups", "Share equally", "Games day"]
QUESTIONS = ["What is happening?", "Joining?", "Taking away?", "Equal groups?",
             "Sharing?"]
Q_FILL = (TEAL, ORANGE, BLUE, PURPLE, GREEN_BAND)

TODAY = {
    1: "count on from the bigger number to add",
    2: "count back to take away",
    3: "make equal groups and skip count",
    4: "share equally so everyone gets the same",
    5: "play games that use all four ways",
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
    if index in (0, 1):
        sym, fill = ("+", TEAL) if index == 0 else ("-", ORANGE)
        return (op_chip(sl, x + 0.55, y + 0.10, sym, 0.70, fill=fill)
                + [textbox(sl, x - 0.10, y + 0.90, 2.00, 0.40,
                           "8, 9, 10" if index == 0 else "15, 14, 13", size=15,
                           bold=True, color=CHALK, align=PP_ALIGN.CENTER)])
    if index == 2:
        return [s for g in groups(sl, x - 0.05, y + 0.25, 3, 3, d=0.56, dot=0.12,
                                  gap=0.08) for s in g]
    if index == 3:
        return [s for g in groups(sl, x + 0.25, y + 0.25, 2, 4, d=0.70, dot=0.13,
                                  gap=0.12, colour=BLUE) for s in g]
    return (op_chip(sl, x + 0.05, y + 0.30, "+", 0.42, fill=TEAL)
            + op_chip(sl, x + 0.50, y + 0.30, "-", 0.42, fill=ORANGE)
            + op_chip(sl, x + 0.95, y + 0.30, "x", 0.42, fill=BLUE)
            + op_chip(sl, x + 1.40, y + 0.30, "÷", 0.42, fill=PURPLE))


def organiser(prs, session_no):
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
                made.append(textbox(sl, x + 0.06, 2.15, 2.18, 0.70, title, size=19,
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
        prs, "Our Week: The Four Operations", "teacher", draw,
        [
            "SAY:",
            "- This week has five maths sessions.",
            "- Today is the card with the blue border: %s." % TODAY[session_no],
            "- For every story we ask: is it joining, taking away, equal groups or",
            "  sharing? Read it with me. Everyone, together, on three.",
            "",
            "DO:",
            "- Choral read the question strip. Point back to it in the I Do, the",
            "  We Do and Your Turn.",
            "",
            "CLICK 1 - the five sessions, today's one highlighted.",
            "CLICK 2 - the question we ask for every story.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning): the planner's own unit",
            "anchor. The same slide returns each session with one more card done.",
        ],
        prompt="Five sessions this week. Today is the blue one.")


# --------------------------------------------------------------------------------------
# Number tracks, counting on and back, clocks, shapes and tallies
# --------------------------------------------------------------------------------------

def track_jumps(sl, x, y, w, low, high, start, hops, back=False, label_size=19):
    """A number line from low to high with `hops` jumps of 1 from `start`,
    forward or back, each caption the number said aloud. Returns
    dict(line=[...], jumps=[[...] per hop])."""
    labels = [str(n) for n in range(low, high + 1)]
    first = start - low
    step = -1 if back else 1
    jumps = [(first + step * i, first + step * (i + 1), str(start + step * (i + 1)))
             for i in range(hops)]
    return L.number_line(sl, x, y, w, labels, jumps, label_size=label_size)


def start_ring(sl, x, w, low, high, start, y):
    """A green ring round the start number on a track_jumps line."""
    step = w / float(high - low)
    cx = x + (start - low) * step
    return I.ring(sl, cx - 0.34, y + 0.08, 0.68, 0.50, color=GREEN, width=3.0)


def clock(sl, x, y, w, h, hour, minute=0):
    r = min(w, h) / 2.0 - 0.04
    parts = L.clock_face(sl, x + w / 2.0, y + h / 2.0, r, hour, minute, marks="fives")
    return [s for key in ("face", "numbers", "hands") for s in parts[key]]


def shape(sl, kind, x, y, w, h, fill=None):
    """A 2D shape. kind: pentagon, hexagon, octagon, rectangle, square,
    triangle, or irregular5 / irregular6 (drawn point by point)."""
    fill = fill or RGBColor(0x8F, 0xB8, 0xDE)
    if kind.startswith("irregular"):
        pts = {"irregular5": [(0.10, 0.85), (0.00, 0.30), (0.45, 0.00), (1.00, 0.40),
                              (0.75, 1.00)],
               "irregular6": [(0.05, 0.55), (0.25, 0.05), (0.80, 0.00), (1.00, 0.45),
                              (0.70, 1.00), (0.20, 0.90)]}[kind]
        builder = sl.shapes.build_freeform(L.Inches(x + pts[0][0] * w),
                                           L.Inches(y + pts[0][1] * h), scale=1.0)
        builder.add_line_segments([(L.Inches(x + px * w), L.Inches(y + py * h))
                                   for px, py in pts[1:]], close=True)
        made = builder.convert_to_shape()
    else:
        auto = {"pentagon": MSO_SHAPE.REGULAR_PENTAGON, "hexagon": MSO_SHAPE.HEXAGON,
                "octagon": MSO_SHAPE.OCTAGON, "rectangle": MSO_SHAPE.RECTANGLE,
                "square": MSO_SHAPE.RECTANGLE,
                "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE}[kind]
        made = add_shape(sl, auto, x, y, w, h)
        if kind == "hexagon":
            made.adjustments[0] = 0.29
    made.fill.solid()
    made.fill.fore_color.rgb = fill
    made.line.color.rgb = CHALK
    made.line.width = Pt(2.0)
    return made


def tally_table(sl, x, y, w, rows, size=18, row_h=0.46):
    """A tally graph: (label, count) rows, tallies in gates of five."""
    import _cd_vis as CD
    lw = w * 0.36
    head = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, row_h)
    head.fill.solid()
    head.fill.fore_color.rgb = CHALK
    head.line.color.rgb = CHALK
    made = [head]
    made.append(textbox(sl, x + 0.08, y, lw, row_h, "Fruit", size=size, bold=True,
                        color=WHITE, anchor=MSO_ANCHOR.MIDDLE))
    made.append(textbox(sl, x + lw, y, w - lw, row_h, "Tally", size=size, bold=True,
                        color=WHITE, anchor=MSO_ANCHOR.MIDDLE))
    for i, (label, count) in enumerate(rows):
        ry = y + (i + 1) * row_h
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x, ry, w, row_h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = WHITE
        cell.line.color.rgb = CHALK
        made.append(cell)
        made.append(textbox(sl, x + 0.08, ry, lw, row_h, label, size=size,
                            bold=True, color=BLACK, anchor=MSO_ANCHOR.MIDDLE))
        made += CD.tally(sl, x + lw, ry + row_h * 0.15, count, h=row_h * 0.70)
    return made


# --------------------------------------------------------------------------------------
# Number Fluency - draw it, then write it, on WHITEBOARDS (Years 1-2)
# --------------------------------------------------------------------------------------

# Grade 1 do all fluency on mini whiteboards, never in a book (Your Turn stays
# in the scrapbook).
PAPER = "whiteboard"


def margins(title):
    """A whiteboard has no margin, date or title."""
    return []


FLUENCY_NOTE = {
    "Addition": [
        "SAY:",
        "- Number fluency: adding. Draw it, then write it.",
        "- Today we choose a way: make ten, a double, or tens and ones.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Scope and sequence row Y1-T4W9-S1 (getting ready for",
        "Year 2). Draw the dots in rows of ten, like a ten frame.",
    ],
    "Subtraction": [
        "SAY:",
        "- Number fluency: taking away. Draw it, cross out, then write it.",
        "- Today we choose a way: back to ten, or tens and ones.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Scope and sequence row Y1-T4W9-S2.",
    ],
    "Multiplication": [
        "SAY:",
        "- Number fluency: rows of. Draw the array, then skip count by the row.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Scope and sequence row Y1-T4W9-S3. The x sign is new",
        "for some: say 'rows of' every time you write it.",
    ],
    "Division": [
        "SAY:",
        "- Number fluency: sharing and halving. Draw the plates, deal one at a",
        "  time, count one plate.",
        "",
        "DO:",
        "- Whiteboards and markers out, boards wiped clean. All fluency is on",
        "  whiteboards: Write it... Chin it... Show me.",
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Scope and sequence row Y1-T4W9-S4. Half means shared",
        "between 2.",
    ],
}


def fluency_trio(op):
    """Returns a fluency_fn for F.session_dce: model, turn, practice."""
    def run(prs, focus, model, turn, practice):
        L.divider_fluency(prs, focus, FLUENCY_NOTE[op])
        for spec, response in ((model, "teacher"), (turn, "whiteboard")):
            I.model_slide(prs, spec["title"], spec["steps"],
                          spec["notes"] + ["", L.click_note(len(spec["steps"]))],
                          base=spec.get("base", ()), response=response, paper=PAPER)
        practice_slide(prs, **practice, paper=PAPER,
                       instruction="Draw it, then write it on your whiteboard. "
                                   "Pick your colour: green, yellow or red.")
    return run


def answer_line(text):
    """An ANSWER line for the top of a slide's notes (the Discovery 1 style)."""
    return ["ANSWER: %s" % text, ""]


def count_slide(prs, title, icon_name, start, hops, back, low, high, texts, answer,
                note_lines, prompt=None, split=None, first_click=True):
    """Counting on (or back) on a number line, built one move per click:
    1 the start number ringed, 2 the first jumps, 3 the rest, 4 the answer.
    texts: the three step lines. first_click=False shows step 1 from the
    start (a faded We Do the class finishes)."""
    split = split or (hops + 1) // 2
    x, w, y = 0.90, 11.50, 5.15

    def draw_live(sl):
        holder = {}

        def line():
            holder["p"] = track_jumps(sl, x, y, w, low, high, start, 0, back=back)

        line()
        labels_x = lambda n: x + (n - low) * w / float(high - low)

        def hop_range(i0, i1):
            made = []
            for i in range(i0, i1):
                a = start + (-i if back else i)
                b = a + (-1 if back else 1)
                left, right = min(labels_x(a), labels_x(b)), max(labels_x(a), labels_x(b))
                arc = add_shape(sl, MSO_SHAPE.LEFT_ARROW if back else MSO_SHAPE.RIGHT_ARROW,
                                left + 0.04, y - 0.58, right - left - 0.08, 0.30)
                arc.fill.solid()
                arc.fill.fore_color.rgb = ORANGE
                arc.line.fill.background()
                made += [arc, textbox(sl, left - 0.10, y - 1.02, right - left + 0.20, 0.40,
                                      str(b), size=18, bold=True, color=RED,
                                      align=PP_ALIGN.CENTER)]
            return made

        one = lambda: (step_line(sl, 0.60, 2.08, 1, texts[0], w=10.6)
                       + [start_ring(sl, x, w, low, high, start, y)])
        steps = [
            capture(sl, lambda: step_line(sl, 0.60, 2.73, 2, texts[1], w=10.6)
                    + hop_range(0, split)),
            capture(sl, lambda: step_line(sl, 0.60, 3.38, 3, texts[2], w=10.6)
                    + hop_range(split, hops)),
            capture(sl, lambda: V.answer_banner(sl, 3.20, 6.02, 6.90, answer, size=28,
                                                h=0.66)),
        ]
        if first_click:
            return [capture(sl, one)] + steps
        one()
        return steps

    return built(prs, title, icon_name, draw_live, note_lines, prompt=prompt,
                 prompt_size=26)


def hops_picture(sl, x, y, w, low, high, start, hops, back=False):
    """A finished count on / back (all jumps showing) for reveals and re-teach."""
    parts = track_jumps(sl, x, y, w, low, high, start, hops, back=back)
    return parts["line"] + [s for j in parts["jumps"] for s in j] + [
        start_ring(sl, x, w, low, high, start, y)]
