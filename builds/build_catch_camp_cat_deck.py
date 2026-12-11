"""
Term 4, Week 7 2026 - Camp Mapping Assessment: the CATCH slideshow that runs
alongside the 4-page Camp Mapping CAT (Year 3/4, Space).

Before the paper: a warm-up, the LI/SC and how the assessment works. Then, for
each Part of the paper, an I Do and a We Do on the same skill, then a Your Turn
slide sending students to that Part's questions:

    Part A  Q1-4    moving on a mat, quarter turns, top view
    Part B  Q5-10   the camp map: grid references, where things are, directions
    Part C  Q11-15  enlarge on a grid, coordinates
    Part D  Q16-19  design your own camp map

Every I Do / We Do uses its OWN maps (Camp Wombat Creek, a different floor mat,
a different coordinate grid, a boat to enlarge, a water tank for top view), so
nothing on a slide is an answer to a question on the paper. Every printed answer
is asserted from the map data below.

Shared machinery: _catch_lib.py, _catch_frames.py, _map_vis.py.

Usage:  python builds/build_catch_camp_cat_deck.py
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import _catch_frames as F
from _catch_frames import built, reflect_slide, review_slide
from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, capture, click_note,
    click_reveal, copy_resources, divider_review, finish, li_sc_slide, notes,
    section_header, white_slide,
)
import _map_vis as M
from _map_vis import (
    BLACK, BLUE, CHALK, GREEN, RED, WHITE, answer_banner, ring, rule_banner,
    step_at, textbox,
)
from _map_common import CURRICULUM

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week7_Camp_Mapping_Assessment")
OUT_NAME = "Session 1, Week 7 - Space_ Camp Mapping Assessment.pptx"
CAT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week7_Space_Mapping_CAT_4Page")
PAPER = os.path.join(os.path.expanduser("~"), "Downloads",
                     "Camp Mapping Assessment new.pdf")
PAPER_HREF = "Resources/Camp Mapping Assessment.pdf"

STEP_X = 6.75
TAN = M.RGBColor(0xD9, 0xB9, 0x8C)

# --------------------------------------------------------------------------------------
# Practice maps - deliberately NOT the maps on the paper
# --------------------------------------------------------------------------------------

M.MAPS["wombat"] = {
    "title": "Camp Wombat Creek", "cols": 7, "rows": 5, "bg": "E3EFD9",
    "features": [["water", 2, 3, 2, 2, "Dam"]],
    "compass_cell": [1, 3],
    "places": [
        ["Huts", 0, 0, "house", "8A5A2B"],
        ["Shop", 3, 0, "shop", "1F6FB2"],
        ["Bird hide", 6, 0, "bird", "8A5A2B"],
        ["Garden", 1, 1, "flower", "C0392B"],
        ["Canteen", 4, 1, "cup", "5A6570"],
        ["Bike track", 0, 2, "bike", "2F6B4F"],
        ["BBQ", 2, 2, "fire", "D35400"],
        ["Nurse", 5, 2, "hospital", "C0392B"],
        ["Games", 6, 3, "game", "6B4F9E"],
        ["Pool", 0, 4, "waves", "1F6FB2"],
        ["Stage", 5, 4, "music", "6B4F9E"],
        ["Bus stop", 6, 4, "bus", "B9770E"],
    ],
}
M.MAPS["tarp"] = {
    "title": "Picnic rug", "cols": 4, "rows": 4, "bg": "FFFFFF", "features": [],
    "places": [
        ["Binoculars", 1, 0, "binoculars", "8A5A2B"],
        ["Map", 3, 0, "map", "1F77B4"],
        ["Tent", 2, 1, "tent", "2F6B4F"],
        ["Shovel", 1, 2, "shovel", "5A6570"],
        ["Boat", 3, 2, "boat", "1F6FB2"],
        ["Star", 0, 3, "star", "D35400"],
    ],
}
M.MAPS["mymap"] = {
    "title": "My camp", "cols": 4, "rows": 4, "bg": "EEF2E6",
    "features": [["water", 3, 0, 1, 2, "Creek"]],
    "places": [
        ["Cabins", 0, 0, "house", "8A5A2B"],
        ["Dining hall", 2, 1, "cutlery", "5A6570"],
        ["Campfire", 2, 2, "fire", "D35400"],
        ["Flagpole", 3, 3, "flag", "C0392B"],
        ["Gate", 0, 3, "exit", "2F6B4F"],
    ],
}

# Part A
M.check(M.walk("tarp", "A4", [("U", 1), ("R", 2), ("U", 1)]) == "C2", "I Do A path")
M.check(M.at("tarp", "C2") == "Tent", "I Do A tent")
M.check(M.walk("tarp", "A4", [("U", 3), ("R", 3)]) == "D1", "I Do A map")
M.check(M.at("tarp", "D1") == "Map", "I Do A map name")
M.check(M.at("tarp", M.walk("tarp", "A4", [("U", 3), ("R", 1)])) == "Binoculars",
        "We Do A 1")
M.check(M.at("tarp", M.walk("tarp", "A4", [("U", 1), ("R", 3)])) == "Boat",
        "We Do A 2")
M.check(M.at("tarp", M.walk("tarp", "A4", [("U", 1), ("R", 1)])) == "Shovel",
        "We Do A 3 fix")
M.check(M.at("tarp", M.walk("tarp", "A4", [("U", 2), ("R", 1)])) is None,
        "We Do A 3 Mia lands on an empty square")
# Part B
M.check(M.ref("wombat", "BBQ") == "C3", "I Do B bbq")
M.check(M.at("wombat", "F3") == "Nurse", "I Do B F3")
M.check(M.place("wombat", "BBQ")[1] == M.place("wombat", "Bike track")[1]
        and M.place("wombat", "BBQ")[0] > M.place("wombat", "Bike track")[0],
        "BBQ east of the Bike track")
M.check(M.at("wombat", "C4") == "Dam", "BBQ north of the Dam")
M.check(M.walk("wombat", "A5", [("N", 2), ("E", 5), ("S", 2)]) == "F5", "I Do B route")
M.check(M.at("wombat", "F5") == "Stage", "I Do B stage")
M.check(M.at("wombat", "C5") == "Dam", "I Do B dam in the way")
M.check(M.ref("wombat", "Canteen") == "E2", "We Do B 1")
M.check(M.at("wombat", "G4") == "Games", "We Do B 2")
M.check(M.walk("wombat", "G1", [("S", 2), ("W", 1)]) == "F3", "We Do B 3")
M.check(M.place("wombat", "Shop")[1] == M.place("wombat", "Huts")[1]
        == M.place("wombat", "Bird hide")[1]
        and M.place("wombat", "Huts")[0] < M.place("wombat", "Shop")[0]
        < M.place("wombat", "Bird hide")[0], "Shop east of Huts, west of Bird hide")
# Part D
M.check(M.ref("mymap", "Campfire") == "C3", "I Do D campfire")
M.check(M.walk("mymap", "A4", [("N", 1), ("E", 2)]) == "C3", "I Do D path")

# Part C coordinates (across, up)
IDO_BOAT, IDO_HUT = (4, 1), (1, 2)
IDO_FINISH = (IDO_HUT[0] + 2, IDO_HUT[1] + 2)
M.check(IDO_FINISH == (3, 4), "I Do C move")
WD_CANOE, WD_KITE, WD_HUT, WD_FLAG = (3, 1), (1, 4), (5, 3), (4, 4)
M.check((WD_CANOE[0] + 2, WD_CANOE[1] + 3) == (5, 4), "We Do C move")
M.check((WD_HUT[0] - WD_KITE[0], WD_HUT[1] - WD_KITE[1]) == (4, -1), "We Do C describe")


def flat(groups):
    return [s for g in groups for s in g]


def path(sl, d, start, moves, **kw):
    return flat(M.path_segments(sl, d, start, moves, **kw))


# --------------------------------------------------------------------------------------
# Front matter
# --------------------------------------------------------------------------------------

TERM_LINE = "Challenge     Week 7, Term 4, 2026"
UNIT_LINE = "Space: Camp Mapping Assessment"

OVERVIEW = [
    ["*Click the session to jump to it", "Assessment session"],
    ["DAILY REVIEW", "Maps and grids warm-up: north, grid references, turns, keys"],
    ["FLUENCY (PLC)", "None - assessment session"],
    ["LESSON FOCUS",
     "Camp Mapping CAT in two sittings. Sitting 1: Parts A and B. Sitting 2: "
     "Parts C and D. Before each Part: I Do and We Do, then students complete "
     "that Part on their own."],
    ["RESOURCES", "Assessment\nAnswer Sheet\nRubric"],
]

TITLE_NOTES = [
    "SAY:",
    "- Today is our Camp Mapping Assessment.",
    "- Before each part, we practise together on a different camp. Then you",
    "  show me what you can do on your own.",
    "",
    "DO:",
    "- Print one Camp Mapping Assessment per student (Resources folder).",
    "- Whiteboards and markers for every We Do. Pencils, rubbers, rulers.",
    "",
    "TEACHER NOTES:",
    "The I Do and We Do slides use their own maps (Camp Wombat Creek, a picnic",
    "rug, a boat, a water tank), never the maps on the paper, so the practice",
    "does not hand out the answers.",
    "Every Year 3/4 class runs this same deck, so results stay comparable.",
    "TWO SITTINGS, about 70 minutes each. Sitting 1: warm-up, LI/SC, Parts A",
    "and B. Sitting 2: Parts C and D, starting at the Part C I Do.",
    "Absent for a sitting: run that sitting's I Do and We Do slides with the",
    "student first, then the same rules for those Parts.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each one.",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors the Camp Mapping CAT assesses,",
    "Levels 2 to 5. The Answer Sheet maps every question to one of these levels.",
    "Year 3 is at standard at Level 3, Year 4 at Level 4.",
    "Part A climbs from Level 2, Parts B and C cover Levels 3 to 5, and Part D",
    "is the extended task.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the plan for today.",
    "",
    "TEACHER NOTES:",
    "Click the session heading to jump to the lesson.",
    "Assessment, Answer Sheet and Rubric open from the Resources folder.",
    "The Answer Sheet and Rubric are for teachers only - do not project them.",
]


M.EXTRA_ICONS += [("walk", "D35400"), ("walk", "2F6B4F"), ("compass", "1B8A8F"),
                  ("draw", "3F7D2B")]


def front_matter(prs):
    M.ensure_icons()
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES)
    F.overview_slide(prs, OVERVIEW, 1, OVERVIEW_NOTES, focus_row_height=1.35)
    table = next(s for s in prs.slides[2].shapes if s.has_table).table
    links = {"Assessment": PAPER_HREF,
             "Answer Sheet": "Resources/Camp Mapping Answer Sheet.pdf",
             "Rubric": "Resources/Camp Mapping Rubric.pdf"}
    for para in table.cell(4, 1).text_frame.paragraphs:
        for run in para.runs:
            if run.text in links:
                run.hyperlink.address = links[run.text]


# --------------------------------------------------------------------------------------
# Generic frames for this deck
# --------------------------------------------------------------------------------------

def qa_slide(prs, title, prompt, draw_left, items, note_lines, icon_name="whiteboard",
             q_size=18, a_size=17):
    """We Do frame: the picture everyone works from on the left, up to four
    questions stacked on the right. Each answer (and anything it draws on the
    picture) arrives on its own click.

    draw_left(sl) -> ctx.  items: dicts with q, a and optional show(sl, ctx).
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.40, 1.30, 6.15, 0.40, prompt, size=16, bold=True, color=CHALK)
    ctx = draw_left(sl)
    n = len(items)
    top, bottom, gap = 1.35, 6.95, 0.10
    h = (bottom - top - gap * (n - 1)) / n
    reveal = []
    for index, item in enumerate(items):
        y = top + index * (h + gap)
        M.panel(sl, 6.85, y, 6.05, h)
        textbox(sl, 7.00, y + 0.10, 5.75, h * 0.55, "%d.  %s" % (index + 1, item["q"]),
                size=q_size, bold=True, color=BLACK)
        reveal.append(capture(sl, lambda y=y, item=item: (
            textbox(sl, 7.00, y + h - 0.50, 5.75, 0.42, item["a"], size=a_size,
                    bold=True, color=GREEN),
            item.get("show") and item["show"](sl, ctx))))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


PART_COLOURS = {"A": M.ORANGE, "B": BLUE, "C": M.RGBColor(0x1B, 0x8A, 0x8F),
                "D": GREEN}


def your_turn(prs, part, name, questions, minutes, reminders, note_lines,
              next_text="Use the picture. Point with your finger as you work."):
    """Send students to one Part of the paper. No animation - it stays up while
    they work."""
    sl = white_slide(prs, "Your Turn: Part %s - %s" % (part, name),
                     icon_name="gridbook")
    colour = PART_COLOURS[part]
    M.box(sl, 0.70, 1.45, 11.95, 1.15, fill=M.RGBColor(0xF4, 0xF6, 0xF4), edge=colour,
          width=3.0, kind=MSO_SHAPE.ROUNDED_RECTANGLE)
    textbox(sl, 0.95, 1.55, 11.45, 0.95,
            ["Now do Part %s on your assessment: %s." % (part, questions),
             "About %d minutes. Work on your own." % minutes],
            size=24, bold=True, color=CHALK, anchor=MSO_ANCHOR.MIDDLE)
    for index, (word, text) in enumerate((
            ("First", "Read the question. Ask me to read it to you if you like."),
            ("Next", next_text),
            ("Then", "Check: did you answer every part of the question?"))):
        y = 2.85 + index * 0.70
        M.chip(sl, 0.95, y, 1.30, 0.55, word, fill=colour, size=18)
        textbox(sl, 2.45, y + 0.05, 10.10, 0.50, text, size=21, bold=True,
                color=BLACK)
    textbox(sl, 0.95, 5.00, 4.0, 0.40, "Remember:", size=19, bold=True, color=colour)
    for index, text in enumerate(reminders):
        y = 5.42 + index * 0.46
        textbox(sl, 1.15, y, 11.40, 0.44, text, size=18, bold=True, color=CHALK)
    notes(sl, "\n".join(note_lines + [
        "",
        "SAME IN EVERY CLASS:",
        "- Time: %d minutes, plus 2 more if most are still writing." % minutes,
        "- Help: read a question aloud on request; never explain it or point.",
        "- Adjustments: follow each student's plan (scribe, extra time).",
        "- Record on your class list who had questions read or adjustments.",
        "- Early finishers: check every answer, then read quietly.",
    ]))
    return sl


def blank_grid(sl, x, y, n, cell, color=CHALK, width=1.5):
    made = []
    for i in range(n + 1):
        made.append(M.line(sl, x + i * cell, y, x + i * cell, y + n * cell,
                           color=color, width=width))
        made.append(M.line(sl, x, y + i * cell, x + n * cell, y + i * cell,
                           color=color, width=width))
    return made


# --------------------------------------------------------------------------------------
# Before the paper
# --------------------------------------------------------------------------------------

def warm_up(prs):
    divider_review(prs, "Maps and grids warm-up", [
        "SAY:",
        "- Before the assessment, a quick warm-up on maps and grids.",
        "",
        "TEACHER NOTES:",
        "Retrieval of the Week 6 maps unit. Four quick questions, about 4 minutes.",
    ])
    return review_slide(
        prs, "Warm-up: Maps and Grids", "Answer on your whiteboard.",
        [
            {"q": "Which way is north on a map?", "a": "Up - to the top of the map"},
            {"q": "Grid reference: letter or number first?",
             "a": "Letter first, then number: B3"},
            {"q": "Which way is a clockwise turn?",
             "a": "The way clock hands go: to the right"},
            {"q": "What does a map's key tell you?", "a": "What each symbol means"},
        ],
        [
            "SAY:",
            "- Warm-up. Four quick questions about maps.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then click to reveal.",
            "- Scan the boards. Name the strategy when it is right: You put the",
            "  letter first - that is how a grid reference works.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Recall, not new teaching. If many boards miss number 2 or 3, the",
            "Part A and Part B I Do slides re-teach them before the paper.",
        ],
        question_size=22, answer_size=21)


def how_it_works(prs):
    sl = white_slide(prs, "How the Assessment Works", icon_name="teacher")
    textbox(sl, 0.70, 1.40, 11.90, 0.50,
            "Four parts. Before each part we practise together on a different camp.",
            size=21, bold=True, color=CHALK)
    cards = [("A", "Moving around", "Questions 1-4", "walk"),
             ("B", "The camp map", "Questions 5-10", "map"),
             ("C", "Grids and coordinates", "Questions 11-15", "compass"),
             ("D", "Design your own map", "Questions 16-19", "draw")]
    colours = {"walk": "D35400", "map": "1F77B4", "compass": "1B8A8F",
               "draw": "3F7D2B"}
    for index, (part, name, qs, pic) in enumerate(cards):
        x = 0.70 + index * 3.02
        colour = PART_COLOURS[part]
        M.box(sl, x, 2.10, 2.85, 3.05, fill=M.RGBColor(0xF4, 0xF6, 0xF4), edge=colour,
              width=2.5, kind=MSO_SHAPE.ROUNDED_RECTANGLE)
        M.chip(sl, x + 0.20, 2.25, 2.45, 0.52, "Part " + part, fill=colour, size=20)
        M.pic(sl, pic, colours[pic], x + 0.93, 2.92, 1.00)
        textbox(sl, x + 0.10, 4.02, 2.65, 0.70, name, size=18, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.10, 4.66, 2.65, 0.40, qs, size=16, bold=True,
                color=colour, align=PP_ALIGN.CENTER)
    for index, text in enumerate(("Try every question - even the hard ones.",
                                  "You can ask me to read a question to you.",
                                  "Practice is on the board. Your answers are your own.")):
        textbox(sl, 1.00, 5.40 + index * 0.50, 11.40, 0.45, text, size=19, bold=True,
                color=BLACK)
    notes(sl, "\n".join([
        "SAY:",
        "- The assessment has four parts.",
        "- Before each part, I show you, then we practise together on a",
        "  different camp. Then you do that part on your own.",
        "- Try every question, even the hard ones. Have a go.",
        "- You can ask me to read any question to you.",
        "",
        "DO:",
        "- Hand out the papers now, face down. Names, class and date on page 1.",
        "",
        "TEACHER NOTES:",
        "Reading questions aloud is allowed. Explaining what a question means, or",
        "pointing at an answer, is not - the practice slides carry the teaching.",
    ]))
    return sl


# --------------------------------------------------------------------------------------
# Part A - moving around
# --------------------------------------------------------------------------------------

def tarp(sl, x, y, cell):
    d = M.grid_map(sl, "tarp", x, y, cell, grid=False)
    blank_grid(sl, x, y, 4, cell, color=M.GRID_INK, width=1.25)
    ax = x + 4 * cell + 0.30
    M.line(sl, ax, y + 4 * cell, ax, y, color=CHALK, width=3.0, arrow=True)
    textbox(sl, ax - 0.50, y + 4 * cell + 0.04, 1.00, 0.30, "forward", size=13,
            color=CHALK, align=PP_ALIGN.CENTER, wrap=False)
    return d


def i_do_a1(prs):
    def draw(sl):
        d = tarp(sl, 1.10, 2.15, 0.95)
        segs = M.path_segments(sl, d, "A4", [("U", 1), ("R", 2), ("U", 1)])
        return [
            [M.cell_ring(sl, d, "A4", color=GREEN)]
            + step_at(sl, STEP_X, 2.20, 1, "Start on the star. Forward means up "
                      "the rug.", w=4.80),
            segs[0] + step_at(sl, STEP_X, 3.05, 2, "1 square forward. Count the "
                              "jump: 1.", w=4.80),
            segs[1] + step_at(sl, STEP_X, 3.90, 3, "2 squares right: 1, 2.", w=4.80),
            segs[2] + [M.cell_ring(sl, d, "C2")]
            + step_at(sl, STEP_X, 4.75, 4, "1 square forward. I land on the Tent.",
                      w=4.80),
            capture(sl, lambda: path(sl, d, "A4", [("U", 3), ("R", 3)], color=BLUE,
                                     numbers=False)
                    + [M.cell_ring(sl, d, "D1", color=BLUE)])
            + step_at(sl, STEP_X, 5.60, 5, "Write it: star to the Map is 3 forward, "
                      "3 right.", w=4.80),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.40, 11.60, "Count the jumps, not the square you start "
                "on.", size=18, h=0.56)),
        ]

    return built(
        prs, "Part A - I Do: Moving on a Mat", "teacher", draw,
        [
            "SAY:",
            "- Watch me follow moves on this picnic rug.",
            "- I start on the star. Forward means up the rug - see the arrow.",
            "- 1 forward: one jump. 2 right: jump 1, jump 2. 1 forward: one jump.",
            "  I land on the Tent.",
            "- Now I write moves myself. Star to the Map: 3 forward, then 3 right.",
            "",
            "THINK ALOUD:",
            "- Did I count the star? No - I am standing on it. Only jumps count.",
            "",
            "CHECK (mid-model): before click 4 - boards: where will 1 more forward",
            "land? Write it... chin it... show me. Expect the Tent.",
            "",
            "CLICK 1 - the start.",
            "CLICK 2 - 1 forward.",
            "CLICK 3 - 2 right.",
            "CLICK 4 - 1 forward, the Tent.",
            "CLICK 5 - writing moves: star to the Map.",
            "CLICK 6 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Prepares Questions 1 and 2 (Level 2). Different rug and objects from",
            "the paper.",
        ],
        prompt="Start on the star. 1 forward, 2 right, 1 forward. Where do I land?")


def corner_path(sl, pts, colour=TAN):
    """A bush track through the points, with a dashed centre line."""
    made = []
    for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
        made.append(M.line(sl, x1, y1, x2, y2, color=colour, width=16))
    for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
        made.append(M.line(sl, x1, y1, x2, y2, color=M.RGBColor(0x8A, 0x5A, 0x2B),
                           width=1.25, dash=True))
    return made


def i_do_a2(prs):
    pts = [(1.30, 5.65), (3.70, 5.65), (3.70, 2.95), (5.70, 2.95)]

    def draw(sl):
        corner_path(sl, pts)
        M.pic(sl, "walk", "2F6B4F", 0.70, 5.38, 0.50)
        M.pic(sl, "flag", "C0392B", 5.62, 2.38, 0.55)
        textbox(sl, 0.60, 5.95, 1.40, 0.30, "START", size=14, bold=True, color=CHALK)
        M.dot_label(sl, 3.70, 5.65, "1", fill=GREEN, d=0.34, size=13)
        M.dot_label(sl, 3.70, 2.95, "2", fill=GREEN, d=0.34, size=13)
        return [
            step_at(sl, STEP_X, 2.20, 1, "Clockwise: the way clock hands turn. "
                    "Anticlockwise: the other way.", w=4.80, size=17),
            step_at(sl, STEP_X, 3.05, 2, "Walk it with your finger. Face the way "
                    "you walk.", w=4.80, size=17),
            capture(sl, lambda: [M.chip(sl, 3.95, 5.05, 2.30, 0.42, "anticlockwise",
                                        fill=BLUE, size=15)])
            + step_at(sl, STEP_X, 3.90, 3, "Corner 1: going right, I turn left to go "
                      "up. Anticlockwise.", w=4.80, size=17),
            capture(sl, lambda: [M.chip(sl, 1.85, 3.25, 1.60, 0.42, "clockwise",
                                        fill=M.ORANGE, size=15)])
            + step_at(sl, STEP_X, 4.75, 4, "Corner 2: going up, I turn right. A "
                      "quarter turn clockwise.", w=4.80, size=17),
            step_at(sl, STEP_X, 5.60, 5, "A quarter turn: like a clock hand "
                    "going from 12 to 3.", w=4.80, size=17),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.40, 11.60, "Turn right = clockwise.   Turn left = "
                "anticlockwise.", size=18, h=0.56)),
        ]

    return built(
        prs, "Part A - I Do: Quarter Turns", "teacher", draw,
        [
            "SAY:",
            "- Clockwise is the way the hands on a clock turn. Anticlockwise is",
            "  the other way.",
            "- When you walk a track, face the way you are walking. Then ask:",
            "  do I turn to my right, or to my left?",
            "- Corner 1: I am walking right across the page. The track goes up.",
            "  That is a turn to my left. Anticlockwise.",
            "- Corner 2: I am walking up. The track goes right. A turn to my right.",
            "  Clockwise.",
            "",
            "DO:",
            "- Stand up. Everyone face the window. Quarter turn clockwise. Back.",
            "  Quarter turn anticlockwise. Quick, 30 seconds.",
            "",
            "CLICK 1 - clockwise and anticlockwise.",
            "CLICK 2 - walk it, facing the way you walk.",
            "CLICK 3 - corner 1, anticlockwise.",
            "CLICK 4 - corner 2, clockwise.",
            "CLICK 5 - what a quarter turn is: 12 to 3 on a clock.",
            "CLICK 6 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Prepares Question 3. Trap: students judge left and right from their",
            "own seat, not from the walker. Fix: turn the page so the walker",
            "faces up, then decide.",
        ],
        prompt="Walk the track. At each corner, which way do I turn?")


def we_do_a1(prs):
    def left(sl):
        return tarp(sl, 1.00, 2.10, 1.10)

    return qa_slide(
        prs, "Part A - We Do: Moves on the Rug", "Picnic rug. Start on the star.",
        left,
        [
            {"q": "Go 3 forward, then 1 right. What do you land on?",
             "a": "The Binoculars",
             "show": lambda sl, d: path(sl, d, "A4", [("U", 3), ("R", 1)])},
            {"q": "Write the moves from the star to the Boat.",
             "a": "1 forward, 3 right (or 3 right, 1 forward)",
             "show": lambda sl, d: path(sl, d, "A4", [("U", 1), ("R", 3)],
                                        color=BLUE)},
            {"q": "Mia says: 2 forward, 1 right gets to the Shovel. Fix it.",
             "a": "1 forward, 1 right. Mia counted the star.",
             "show": lambda sl, d: [M.cell_ring(sl, d, "B3", color=GREEN)]},
        ],
        [
            "SAY:",
            "- Your turn with me. Same rug. Start on the star every time.",
            "- ASK: 3 forward, then 1 right. What do you land on? 15 sec.",
            "  Write it... chin it... show me. EXPECT: the Binoculars.",
            "- ASK: Write the moves from the star to the Boat. 20 sec.",
            "  Write it... chin it... show me. EXPECT: 1 forward, 3 right.",
            "  ACCEPT: 3 right, 1 forward.",
            "- ASK: Mia made a mistake. Find it and fix it. 30 sec.",
            "  Write it... chin it... show me.",
            "  EXPECT: 1 forward, 1 right - Mia counted the star as a jump.",
            "",
            "DO:",
            "- Cold call after number 3: How do you know? Then bounce: Do you",
            "  agree? Add one thing. Stem: I know it is ... because ...",
            "",
            "CLICK 1 - number 1, with the path.",
            "CLICK 2 - number 2, with the path.",
            "CLICK 3 - number 3, the fix.",
            "",
            "TEACHER NOTES:",
            "DECISION: 80 percent or more boards right on number 3 - move on.",
            "Fewer - redo number 3 once with a finger on the rug, counting jumps",
            "out loud, then move on.",
        ])


def tank_views(sl, x, y):
    """Three drawings of a round water tank: front, top, and a 3D sketch."""
    fill = M.RGBColor(0x9C, 0xC9, 0xE4)
    edge = M.RGBColor(0x1D, 0x5F, 0x86)
    centres = []
    for index, letter in enumerate("ABC"):
        bx = x + index * 1.95
        M.box(sl, bx, y, 1.80, 1.90, fill=WHITE, edge=M.RGBColor(0xA6, 0xA6, 0xA6),
              kind=MSO_SHAPE.ROUNDED_RECTANGLE)
        textbox(sl, bx + 0.10, y + 0.06, 0.40, 0.36, letter, size=18, bold=True,
                color=CHALK)
        centres.append((bx + 0.90, y + 0.95))
    # A - 3D sketch: a cylinder
    M.box(sl, x + 0.40, y + 0.45, 1.00, 1.25, fill=fill, edge=edge, width=1.5,
          kind=MSO_SHAPE.CAN)
    # B - front view: a rectangle with a tap
    M.box(sl, x + 1.95 + 0.40, y + 0.55, 1.00, 1.10, fill=fill, edge=edge, width=1.5)
    M.box(sl, x + 1.95 + 0.80, y + 1.35, 0.20, 0.12, fill=edge, edge=None)
    # C - top view: a circle with a lid
    M.box(sl, x + 3.90 + 0.35, y + 0.50, 1.10, 1.10, fill=fill, edge=edge, width=1.5,
          kind=MSO_SHAPE.OVAL)
    M.box(sl, x + 3.90 + 0.75, y + 0.90, 0.30, 0.30, fill=edge, edge=None,
          kind=MSO_SHAPE.OVAL)
    return centres


def we_do_a2(prs):
    pts = [(1.40, 6.30), (1.40, 3.90), (4.10, 3.90), (4.10, 5.90)]

    def draw(sl):
        M.panel(sl, 0.40, 1.45, 5.95, 5.50)
        textbox(sl, 0.60, 1.55, 5.60, 0.80,
                "1. Walk the track. Is each corner a quarter turn clockwise or "
                "anticlockwise?", size=17, bold=True, color=BLACK)
        corner_path(sl, pts)
        M.pic(sl, "walk", "2F6B4F", 0.70, 6.05, 0.45)
        M.pic(sl, "flag", "C0392B", 3.90, 5.95, 0.45)
        M.dot_label(sl, 1.40, 3.90, "1", fill=GREEN, d=0.34, size=13)
        M.dot_label(sl, 4.10, 3.90, "2", fill=GREEN, d=0.34, size=13)

        M.panel(sl, 6.65, 1.45, 6.25, 5.50)
        textbox(sl, 6.85, 1.55, 5.90, 0.80,
                "2. A water tank. Which drawing is the top view? A, B or C?",
                size=17, bold=True, color=BLACK)
        centres = tank_views(sl, 6.88, 2.55)
        return [
            capture(sl, lambda: [M.chip(sl, 1.65, 3.30, 2.40, 0.42,
                                        "1: clockwise", fill=M.ORANGE, size=15)]),
            capture(sl, lambda: [M.chip(sl, 4.35, 4.30, 1.85, 0.42, "2: clockwise",
                                        fill=M.ORANGE, size=15),
                                 textbox(sl, 4.45, 4.85, 1.85, 1.00,
                                         ["Both turns", "are to the right."],
                                         size=16, bold=True, color=GREEN)]),
            capture(sl, lambda: [ring(sl, centres[2][0], centres[2][1], 1.95, 2.10)]
                    + answer_banner(sl, 6.85, 4.75, 5.90, "C - a circle", size=24,
                                    h=0.62)
                    + [textbox(sl, 6.85, 5.50, 5.90, 1.30,
                               ["From the sky you look straight down.",
                                "You see only the round top. B is the front;",
                                "A is a 3D sketch."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return built(
        prs, "Part A - We Do: Turns and Top View", "whiteboard", draw,
        [
            "SAY:",
            "- Two more with me before Part A.",
            "- ASK: Corner 1. Finger on the track, face the way you walk. Clockwise",
            "  or anticlockwise? 15 sec. Voices off - right hand up for clockwise,",
            "  left hand up for anticlockwise.",
            "  EXPECT: clockwise - walking up, I turn right.",
            "- ASK: Corner 2? Same signal. EXPECT: clockwise - walking right, I",
            "  turn right to go down.",
            "- ASK: Which drawing is the water tank from above? 10 sec.",
            "  Fingers: 1 for A, 2 for B, 3 for C. Voices off. EXPECT: C.",
            "",
            "DO:",
            "- Cold call on corner 2: How do you know? Stem: I know it is ...",
            "  because ...",
            "",
            "CLICK 1 - corner 1.",
            "CLICK 2 - corner 2.",
            "CLICK 3 - the top view.",
            "",
            "TEACHER NOTES:",
            "Both corners turn the same way on purpose: students who assume one of",
            "each are guessing. Prepares Questions 3 and 4.",
            "DECISION: 80 percent or more right on both corners - go to Your Turn.",
            "Fewer - everyone stands, faces the way the walker goes and turns at",
            "corner 1 together, then go anyway.",
        ])


def your_turn_a(prs):
    return your_turn(
        prs, "A", "Moving around", "Questions 1 to 4", 10,
        ["Count the jumps, not the square you start on.",
         "Face the way the walker goes. Right = clockwise.",
         "Top view = looking straight down from the sky."],
        [
            "SAY:",
            "- Now it is your turn. Part A, Questions 1 to 4, on your own.",
            "- About 10 minutes. Put your pencil down when you finish, and check.",
            "",
            "DO:",
            "- Circulate. Follow the rules below.",
            "",
            "TEACHER NOTES:",
            "Leave this slide up while students work.",
        ])


# --------------------------------------------------------------------------------------
# Part B - the camp map
# --------------------------------------------------------------------------------------

def wombat(sl, x=1.00, y=2.55, cell=0.70, **kw):
    return M.grid_map(sl, "wombat", x, y, cell, compass="cell", **kw)


def i_do_b1(prs):
    def draw(sl):
        d = wombat(sl)
        return [
            [M.column_band(sl, d, "C")]
            + step_at(sl, STEP_X, 2.20, 1, "Find the BBQ. Look up its column: "
                      "C.", w=4.80),
            [M.row_band(sl, d, 3)]
            + step_at(sl, STEP_X, 3.05, 2, "Look across its row: 3.", w=4.80),
            [M.cell_ring(sl, d, "C3")]
            + step_at(sl, STEP_X, 3.90, 3, "Letter first, then number: C3.", w=4.80),
            [M.cell_ring(sl, d, "A3", color=M.PURPLE)]
            + step_at(sl, STEP_X, 4.75, 4, "Where is it? East of the Bike track, "
                      "north of the Dam.", w=4.80),
            [M.cell_ring(sl, d, "F3", color=GREEN)]
            + step_at(sl, STEP_X, 5.60, 5, "Backwards: what is in F3? Column F, "
                      "row 3: the Nurse.", w=4.80),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.40, 11.60, "Grid reference: the letter across the top, "
                "then the number down the side.", size=18, h=0.56)),
        ]

    return built(
        prs, "Part B - I Do: Grid References", "teacher", draw,
        [
            "SAY:",
            "- This is Camp Wombat Creek - a practice camp.",
            "- I want the BBQ. I go straight up its column: C.",
            "- Then across its row to the side: 3.",
            "- Letter first, then number: C3.",
            "- To say where it is, I use two other places. It is east of the",
            "  Bike track and north of the Dam.",
            "- Backwards: F3. Column F, row 3. The Nurse.",
            "",
            "THINK ALOUD:",
            "- East is to the right on this map, because north is up.",
            "",
            "CLICK 1 - the column, C.",
            "CLICK 2 - the row, 3.",
            "CLICK 3 - C3.",
            "CLICK 4 - describing where, using two places.",
            "CLICK 5 - from a grid reference to a place.",
            "CLICK 6 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Prepares Questions 5 to 8. Practice camp only - never the Camp",
            "Kookaburra map on the paper.",
        ],
        prompt="Where is the BBQ? Give its grid reference.")


def i_do_b2(prs):
    def draw(sl):
        d = wombat(sl)
        blocked = capture(sl, lambda: path(sl, d, "A5", [("E", 1)], color=RED,
                                           numbers=False))
        cx, cy = d.centre("C5")
        segs = M.path_segments(sl, d, "A5", [("N", 2), ("E", 5), ("S", 2)])
        return [
            [M.cell_ring(sl, d, "A5", color=GREEN), M.cell_ring(sl, d, "F5",
                                                               color=M.PURPLE)]
            + step_at(sl, STEP_X, 2.20, 1, "Start: Pool, A5. Stop: Stage, F5.",
                      w=4.80),
            blocked + capture(sl, lambda: [textbox(
                sl, cx - 0.30, cy - 0.30, 0.60, 0.60, "X", size=30, bold=True,
                color=RED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)])
            + step_at(sl, STEP_X, 3.05, 2, "Straight east? No - C5 is the Dam!",
                      w=4.80),
            segs[0] + step_at(sl, STEP_X, 3.90, 3, "Go 2 squares N to A3.", w=4.80),
            segs[1] + step_at(sl, STEP_X, 4.75, 4, "Go 5 squares E to F3.", w=4.80),
            segs[2] + step_at(sl, STEP_X, 5.60, 5, "Go 2 squares S to F5, the "
                              "Stage.", w=4.80),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.40, 11.60, "Each direction: which way (N, S, E, W), "
                "how many squares, which square you reach.", size=17, h=0.56)),
        ]

    return built(
        prs, "Part B - I Do: Directions Around the Dam", "teacher", draw,
        [
            "SAY:",
            "- I want to walk from the Pool, A5, to the Stage, F5.",
            "- Straight east? Watch - C5 is the Dam. That path does not work.",
            "- So I go 2 squares north to A3 first. Count the jumps: 1, 2.",
            "- Then 5 squares east to F3. Then 2 squares south to F5. The Stage.",
            "- Each direction has three things: which way, how many squares, and",
            "  the grid reference I reach.",
            "",
            "CHECK (mid-model): before click 4 - boards: after 5 east, which",
            "square am I in? Write it... chin it... show me. Expect F3.",
            "",
            "CLICK 1 - start and stop.",
            "CLICK 2 - the path into the Dam.",
            "CLICK 3 - 2 north.",
            "CLICK 4 - 5 east.",
            "CLICK 5 - 2 south.",
            "CLICK 6 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Prepares Questions 9 and 10. Trap: north goes UP the map, so the row",
            "number gets smaller.",
        ],
        prompt="Write directions from the Pool to the Stage.")


def we_do_b(prs):
    def left(sl):
        return M.grid_map(sl, "wombat", 0.80, 2.25, 0.80, compass="cell")

    return qa_slide(
        prs, "Part B - We Do: Camp Wombat Creek", "Use the map. Letter first.",
        left,
        [
            {"q": "Write the grid reference for the Canteen.", "a": "E2",
             "show": lambda sl, d: [M.cell_ring(sl, d, "E2", color=GREEN)]},
            {"q": "What is in G4?", "a": "The Games",
             "show": lambda sl, d: [M.cell_ring(sl, d, "G4", color=GREEN)]},
            {"q": "Start at the Bird hide. Go 2 squares S, then 1 square W. Where?",
             "a": "F3 - the Nurse",
             "show": lambda sl, d: path(sl, d, "G1", [("S", 2), ("W", 1)])},
            {"q": "Describe where the Shop is. Use two places.",
             "a": "East of the Huts, west of the Bird hide"},
        ],
        [
            "SAY:",
            "- Your turn with me, on Camp Wombat Creek.",
            "- ASK: Grid reference for the Canteen? 15 sec.",
            "  Write it... chin it... show me. EXPECT: E2.",
            "- ASK: What is in G4? 15 sec. Write it... chin it... show me.",
            "  EXPECT: the Games.",
            "- ASK: Bird hide, 2 south, 1 west. Where? 20 sec.",
            "  Write it... chin it... show me. EXPECT: F3, the Nurse.",
            "- ASK: Where is the Shop? Use two places. 30 sec. Turn and tell",
            "  your partner, then write it. Stem: The Shop is ... of the ...",
            "  Write it... chin it... show me.",
            "  EXPECT: east of the Huts, west of the Bird hide.",
            "  ACCEPT: any two correct places, e.g. north-west of the Canteen.",
            "",
            "DO:",
            "- Cold call after number 3: How do you know? Then bounce: Do you",
            "  agree? Add one thing.",
            "",
            "DECISION: 80 percent or more boards right - go to Your Turn. Fewer -",
            "redo number 3 once with a finger on the map, then go anyway.",
            "",
            "CLICK 1 - number 1.",
            "CLICK 2 - number 2.",
            "CLICK 3 - number 3, with the path.",
            "CLICK 4 - number 4.",
            "",
            "TEACHER NOTES:",
            "Boards showing 2E on number 1: letter first, then number. Boards",
            "showing F2 or G3 on number 3: count the jumps, south is down.",
        ], q_size=18, a_size=17)


def your_turn_b(prs):
    return your_turn(
        prs, "B", "The camp map", "Questions 5 to 10", 15,
        ["Letter first, then number. North is up the map.",
         "Use two other places to say where something is.",
         "Directions: which way, and how many squares."],
        [
            "SAY:",
            "- Part B now, Questions 5 to 10, on your own. About 15 minutes.",
            "- Use the map on page 2. Point with your finger as you go.",
            "",
            "DO:",
            "- Circulate. Follow the rules below.",
            "",
            "TEACHER NOTES:",
            "END OF SITTING 1: collect the papers after Part B. Sitting 2 starts",
            "at the Part C I Do.",
        ])


# --------------------------------------------------------------------------------------
# Part C - grids and coordinates
# --------------------------------------------------------------------------------------

def pt(cg, p):
    ox, oy = cg["origin"]
    return ox + p[0] * cg["cell"], oy - p[1] * cg["cell"]


def i_do_c1(prs):
    def draw(sl):
        cg = M.coord_grid(sl, 1.30, 2.30, 5, 0.76, size=15)
        ox, oy = cg["origin"]
        bx, by = pt(cg, IDO_BOAT)
        hx, hy = pt(cg, IDO_HUT)
        fx, fy = pt(cg, IDO_FINISH)
        return [
            capture(sl, lambda: [M.box(sl, ox - 0.12, oy - 0.12, 0.24, 0.24,
                                       fill=None, edge=GREEN, width=3.0,
                                       kind=MSO_SHAPE.OVAL)])
            + step_at(sl, STEP_X, 2.20, 1, "Numbers are on the lines. Start where "
                      "the 0s meet.", w=4.80),
            capture(sl, lambda: [M.line(sl, ox, oy, bx, oy, color=BLUE, width=3.5,
                                        arrow=True),
                                 M.line(sl, bx, oy, bx, by, color=M.PATH, width=3.5,
                                        arrow=True)]
                    + M.coord_point(sl, ox, oy, cg["cell"], IDO_BOAT[0], IDO_BOAT[1],
                                    "Boat", RED, 15))
            + step_at(sl, STEP_X, 3.05, 2, "The Boat: across 4 first, then up 1. "
                      "(4, 1).", w=4.80),
            capture(sl, lambda: M.coord_point(sl, ox, oy, cg["cell"], IDO_HUT[0],
                                              IDO_HUT[1], "Hut", M.PURPLE, 15))
            + step_at(sl, STEP_X, 3.90, 3, "Plot (1, 2): across 1, up 2. Dot where "
                      "the lines cross.", w=4.80),
            capture(sl, lambda: [M.line(sl, hx, hy, fx, hy, color=BLUE, width=3.5,
                                        arrow=True),
                                 M.line(sl, fx, hy, fx, fy, color=M.PATH, width=3.5,
                                        arrow=True)]
                    + M.coord_point(sl, ox, oy, cg["cell"], IDO_FINISH[0],
                                    IDO_FINISH[1], "", GREEN, 15))
            + step_at(sl, STEP_X, 4.75, 4, "From the Hut: 2 east, 2 north. I finish "
                      "at (3, 4).", w=4.80),
            step_at(sl, STEP_X, 5.60, 5, "Every point sits exactly where two "
                    "lines cross.", w=4.80),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.55, 11.60, "Coordinates: across first, then up. "
                "(across, up)", size=18, h=0.40)),
        ]

    return built(
        prs, "Part C - I Do: Coordinates", "teacher", draw,
        [
            "SAY:",
            "- On a coordinate grid the numbers sit on the lines, starting at 0.",
            "- I always start where the two 0s meet.",
            "- The Boat: I go across first - 4. Then up - 1. That is (4, 1).",
            "- To plot (1, 2), I go across 1, then up 2, and put my dot where the",
            "  lines cross. That is the Hut.",
            "- From the Hut I move 2 east and 2 north. Across to 3, up to 4: (3, 4).",
            "",
            "THINK ALOUD:",
            "- Across first, then up - like walking along the hall, then up the",
            "  stairs.",
            "",
            "CLICK 1 - the start, where the 0s meet.",
            "CLICK 2 - reading the Boat, (4, 1).",
            "CLICK 3 - plotting the Hut, (1, 2).",
            "CLICK 4 - a move: 2 east, 2 north.",
            "CLICK 5 - every point sits where two lines cross.",
            "CLICK 6 - the big idea.",
            "",
            "TEACHER NOTES:",
            "SITTING 2 STARTS HERE: hand papers back, then say:",
            "- We are learning to show what we know about maps, grids and",
            "  directions. Today: Parts C and D.",
            "- Try every question. I can read a question to you. Your answers are",
            "  your own.",
            "Prepares Questions 12 to 14 (coordinates). The paper prints the same",
            "rule above its grid, so this is not extra help.",
        ],
        prompt="Read and plot points on a coordinate grid.")


BOAT = [  # (x1, y1, x2, y2) in squares from the top-left corner of a 4 x 4 grid
    ("hull", [(0, 3, 4, 3), (4, 3, 3, 4), (3, 4, 1, 4), (1, 4, 0, 3)]),
    ("mast", [(2, 0, 2, 3)]),
    ("sail", [(2, 0, 4, 2), (4, 2, 2, 2)]),
]


def boat_lines(sl, x, y, cell, parts, colour, width):
    made = []
    for _, segs in BOAT:
        if _ not in parts:
            continue
        for x1, y1, x2, y2 in segs:
            made.append(M.line(sl, x + x1 * cell, y + y1 * cell, x + x2 * cell,
                               y + y2 * cell, color=colour, width=width))
    return made


def i_do_c2(prs):
    sx, sy, sc = 0.80, 3.10, 0.40
    bx, by, bc = 3.05, 2.30, 0.95

    def draw(sl):
        blank_grid(sl, sx, sy, 4, sc, color=M.GRID_INK, width=1.0)
        boat_lines(sl, sx, sy, sc, ("hull", "mast", "sail"), CHALK, 3.0)
        textbox(sl, sx, sy + 4 * sc + 0.05, 1.60, 0.30, "small grid", size=13,
                color=CHALK, align=PP_ALIGN.CENTER)
        blank_grid(sl, bx, by, 4, bc, color=M.GRID_INK, width=1.25)
        textbox(sl, bx, by + 4 * bc + 0.05, 4 * bc, 0.30, "big grid", size=13,
                color=CHALK, align=PP_ALIGN.CENTER)
        x0 = 7.45
        return [
            step_at(sl, x0, 2.20, 1, "Count the squares: both are 4 by 4.",
                    w=4.20, size=17),
            capture(sl, lambda: boat_lines(sl, bx, by, bc, ("hull",), BLUE, 4.0))
            + step_at(sl, x0, 3.05, 2, "Hull: copy each line through the same "
                      "squares.", w=4.20, size=17),
            capture(sl, lambda: boat_lines(sl, bx, by, bc, ("mast",), M.PATH, 4.0))
            + step_at(sl, x0, 3.90, 3, "Mast: up the middle line, from the hull "
                      "to the top.", w=4.20, size=17),
            capture(sl, lambda: boat_lines(sl, bx, by, bc, ("sail",), RED, 4.0))
            + step_at(sl, x0, 4.75, 4, "Sail: corner to corner through each "
                      "square, then back.", w=4.20, size=17),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.50, 11.60, "Same squares, same place in each square. "
                "Only the squares get bigger.", size=18, h=0.45)),
        ]

    return built(
        prs, "Part C - I Do: Make a Picture Bigger", "teacher", draw,
        [
            "SAY:",
            "- I want this boat bigger. Both grids are 4 squares by 4 squares.",
            "- I copy one square at a time. The hull runs along the line 1 square",
            "  up from the bottom, then slopes in to the bottom line.",
            "- The mast goes up the middle line, from the hull to the top.",
            "- The sail goes corner to corner through each square, then straight",
            "  back to the mast.",
            "- Same squares, same place in each square. Only the squares are bigger.",
            "",
            "CLICK 1 - count the squares.",
            "CLICK 2 - the hull.",
            "CLICK 3 - the mast.",
            "CLICK 4 - the sail.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Prepares Question 11. A boat, not the paper's picture. Trap: drawing",
            "a bigger boat by eye. Fix: finger on the small square, find the same",
            "square on the big grid, copy just that bit.",
        ],
        prompt="Copy the boat onto the big grid, one square at a time.")


def we_do_c(prs):
    pts = [(WD_CANOE, "Canoe", RED), (WD_KITE, "Kite", BLUE), (WD_HUT, "Hut", M.PURPLE)]

    def left(sl):
        cg = M.coord_grid(sl, 1.20, 2.30, 5, 0.80, size=15)
        ox, oy = cg["origin"]
        for (px, py), label, colour in pts:
            M.coord_point(sl, ox, oy, cg["cell"], px, py, label, colour, 15)
        return cg

    def plot_flag(sl, cg):
        ox, oy = cg["origin"]
        return M.coord_point(sl, ox, oy, cg["cell"], WD_FLAG[0], WD_FLAG[1], "Flag",
                             GREEN, 15)

    def canoe_move(sl, cg):
        ax, ay = pt(cg, WD_CANOE)
        ex, ey = pt(cg, (WD_CANOE[0] + 2, WD_CANOE[1] + 3))
        return [M.line(sl, ax, ay, ex, ay, color=M.PATH, width=3.5, arrow=True),
                M.line(sl, ex, ay, ex, ey, color=M.PATH, width=3.5, arrow=True)]

    return qa_slide(
        prs, "Part C - We Do: Coordinates", "Across first, then up.",
        left,
        [
            {"q": "Write the coordinates of the Kite.", "a": "(1, 4): 1 across, 4 up"},
            {"q": "Plot the Flag at (4, 4).", "a": "4 across, then 4 up",
             "show": plot_flag},
            {"q": "Start at the Canoe. Move 2 east and 3 north. Where do you finish?",
             "a": "(5, 4)", "show": canoe_move},
            {"q": "Describe the move from the Kite to the Hut.",
             "a": "4 east (right) and 1 south (down)"},
        ],
        [
            "SAY:",
            "- Your turn with me. Across first, then up.",
            "- ASK: Coordinates of the Kite? 15 sec. Write it... chin it... show me.",
            "  EXPECT: (1, 4).",
            "- ASK: The Flag is at (4, 4). Write the across number, then the up",
            "  number. 15 sec. Write it... chin it... show me.",
            "  EXPECT: across 4, up 4. Then click to plot it.",
            "- ASK: Canoe, 2 east, 3 north. Where? 20 sec.",
            "  Write it... chin it... show me. EXPECT: (5, 4).",
            "- ASK: Kite to Hut - describe the move. 30 sec. Turn and tell, then",
            "  write it. Write it... chin it... show me.",
            "  EXPECT: 4 east and 1 south.",
            "",
            "DO:",
            "- Cold call after number 1: How do you know it is not (4, 1)? Stem:",
            "  I know it is ... because ...",
            "",
            "CLICK 1 - number 1.",
            "CLICK 2 - number 2, the Flag plotted.",
            "CLICK 3 - number 3, with the move.",
            "CLICK 4 - number 4.",
            "",
            "TEACHER NOTES:",
            "Boards showing (4, 1) for the Kite have the order backwards: across",
            "first, then up.",
            "DECISION: 80 percent or more boards right - go to Your Turn. Fewer -",
            "re-model the Kite once (finger across, then up), then go anyway.",
        ], q_size=18, a_size=17)


def your_turn_c(prs):
    return your_turn(
        prs, "C", "Grids and coordinates", "Questions 11 to 15", 15,
        ["Copy a picture one square at a time.",
         "Coordinates: start where the 0s meet. Across first, then up."],
        [
            "SAY:",
            "- Part C now, Questions 11 to 15, on your own. About 15 minutes.",
            "- Read the box above the grid on page 3 before you start.",
            "",
            "DO:",
            "- Circulate. Follow the rules below.",
            "",
            "TEACHER NOTES:",
            "The Answer Sheet gives the curriculum level of each question.",
        ])


# --------------------------------------------------------------------------------------
# Part D - design your own camp map
# --------------------------------------------------------------------------------------

def key_with_creek(sl, x, y, w=1.95, row_h=0.40):
    """The map's key plus a row for the creek, which map_key leaves out."""
    made = M.map_key(sl, "mymap", x, y, w, row_h=row_h, size=13)
    ry = y + 0.44 + 5 * row_h
    made[0].height = M.Inches(0.46 + 6 * row_h)
    made.append(M.box(sl, x + 0.16, ry + 0.05, row_h - 0.10, row_h - 0.12,
                      fill=M.WATER, edge=M.WATER_EDGE, width=1.0,
                      kind=MSO_SHAPE.ROUNDED_RECTANGLE))
    made.append(textbox(sl, x + 0.14 + row_h + 0.06, ry, w - row_h - 0.34,
                        row_h - 0.04, "Creek", size=13, color=BLACK,
                        anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    return made


def i_do_d(prs):
    x, y, cell = 1.40, 2.35, 0.95

    def draw(sl):
        made = capture(sl, lambda: M.grid_map(sl, "mymap", x, y, cell))
        d = M.Drawn("mymap", x, y, cell)
        # Split what the map drew: letters/numbers and names arrive later.
        letters, names, rest = [], [], []
        for shape in made:
            text = shape.text_frame.text if shape.has_text_frame else ""
            if text in ("A", "B", "C", "D", "1", "2", "3", "4"):
                letters.append(shape)
            elif text and text != "Creek":
                names.append(shape)
            else:
                rest.append(shape)
        d.labels = names
        key_x = 5.40
        tx, ty = x + 2 * cell, y + 4 * cell - 3 * cell
        steps_x = 7.55
        return [
            rest + step_at(sl, steps_x, 2.20, 1, "Draw each place from above, in "
                           "its own square.", w=4.20, size=17),
            capture(sl, lambda: key_with_creek(sl, key_x, 2.30))
            + step_at(sl, steps_x, 2.98, 2, "Make a key: one symbol for each "
                      "place.", w=4.20, size=17),
            letters + [M.cell_ring(sl, d, "C3")]
            + step_at(sl, steps_x, 3.76, 3, "Letters across, numbers down. "
                      "Campfire: C3.", w=4.20, size=17),
            names + capture(sl, lambda: M.compass_rose(sl, 6.35, 6.05, r=0.33,
                                                       size=13, gap=0.15))
            + step_at(sl, steps_x, 4.54, 4, "Label every place. Add a compass.",
                      w=4.20, size=17),
            capture(sl, lambda: path(sl, d, "A4", [("N", 1), ("E", 2)]))
            + step_at(sl, steps_x, 5.32, 5, "Gate to Campfire: 1 square N to A3, "
                      "2 squares E to C3.", w=4.20, size=17),
            capture(sl, lambda: [
                textbox(sl, tx - 0.25, ty - 0.27, 0.50, 0.54, "X", size=28,
                        bold=True, color=RED, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE),
                textbox(sl, x - 0.55, y + 4 * cell + 0.02, 0.70, 0.30, "(0, 0)",
                        size=12, bold=True, color=RED, wrap=False)])
            + step_at(sl, steps_x, 6.10, 6, "Challenge: (0, 0) is bottom-left. X "
                      "is at (2, 3).", w=4.20, size=17),
        ]

    return built(
        prs, "Part D - I Do: Plan a Camp Map", "teacher", draw,
        [
            "SAY:",
            "- Here is how I plan my own camp map. Mine is small - yours is bigger.",
            "- I draw each place from above, one per square, and a creek.",
            "- I make a key: one symbol for each place.",
            "- Letters across the top, numbers down the side. My Campfire is C3.",
            "- I label every place and add a compass, north up.",
            "- My path: Gate in A4, 1 square north to A3, 2 squares east to C3.",
            "- Challenge: the bottom-left corner is (0, 0). Across 2, up 3. I hide",
            "  my treasure where those lines cross: (2, 3).",
            "",
            "CLICK 1 - places drawn from above.",
            "CLICK 2 - the key.",
            "CLICK 3 - letters, numbers and the Campfire's grid reference.",
            "CLICK 4 - labels and a compass.",
            "CLICK 5 - the path and its directions.",
            "CLICK 6 - the challenge: treasure at a point.",
            "",
            "TEACHER NOTES:",
            "Prepares Questions 16 to 19. Students design their own camp, so this",
            "model cannot be copied as an answer. The paper's checklist is the",
            "success criteria for Question 16.",
        ],
        prompt="Watch how I plan my own camp map.")


def your_turn_d(prs):
    return your_turn(
        prs, "D", "Design your own camp map", "Questions 16 to 19", 20,
        ["Tick each thing on the checklist as you draw it.",
         "Every symbol goes in your key. Label every place.",
         "Directions: grid references and N, S, E or W."],
        [
            "SAY:",
            "- Part D: design your own camp. Questions 16 to 19. About 20 minutes.",
            "- Use the checklist on page 4. Tick each thing as you add it.",
            "",
            "DO:",
            "- Circulate. Follow the rules below.",
            "",
            "TEACHER NOTES:",
            "Question 19 is the Level 5 challenge. Mark Part D against the student's",
            "own map (see the Answer Sheet).",
        ],
        next_text="Use your own map and the checklist on page 4.")


def check_slide(prs):
    sl = white_slide(prs, "Before You Hand It In", icon_name="tick", icon_x=11.55,
                     icon_size=1.0)
    items = ["Name, class and date on page 1.",
             "I tried every question - even the hard ones.",
             "Grid references: letter first, then number.",
             "Coordinates: across first, then up.",
             "My map has a key, labels, a compass and letters and numbers."]
    for index, text in enumerate(items):
        y = 1.75 + index * 1.02
        M.box(sl, 1.00, y, 0.62, 0.62, fill=WHITE, edge=GREEN, width=2.5)
        textbox(sl, 1.95, y + 0.06, 10.60, 0.60, text, size=27, bold=True,
                color=BLACK)
    notes(sl, "\n".join([
        "SAY:",
        "- Before you hand it in, check these five things.",
        "- Read them with me. Everyone, together, on three.",
        "",
        "DO:",
        "- Give 3 minutes of checking time. Collect the papers.",
        "",
        "TEACHER NOTES:",
        "Mark with the Answer Sheet and the Rubric in the Resources folder.",
    ]))
    return sl


# --------------------------------------------------------------------------------------
# Assemble
# --------------------------------------------------------------------------------------

def lesson(prs):
    header = section_header(prs, "Assessment", "Camp Mapping Assessment", [
        "SAY:",
        "- Today: our Camp Mapping Assessment.",
        "",
        "TEACHER NOTES:",
        "Order: warm-up, LI/SC, how it works, then Parts A to D. Each Part is",
        "I Do, We Do, then Your Turn on the paper. Two sittings: split after",
        "Part B (see the title slide notes).",
    ])
    warm_up(prs)
    li_sc_slide(
        prs, "We are learning to show what we know about maps, grids and directions.",
        ["follow and give directions on a grid.",
         "find and name places with grid references.",
         "use coordinates and draw my own camp map with a key."],
        [
            "SAY:",
            "- Today we show what we know about maps, grids and directions.",
            "- Read the success criteria with me. Everyone, together, on three.",
            "",
            "TEACHER NOTES:",
            "Criterion 1 is Part A (Level 2-3), criterion 2 is Part B (Levels 3-4),",
            "criterion 3 is Parts C and D (Levels 4-5).",
        ])
    F.explore_needs(prs, "Camp Mapping Assessment", PAPER_HREF, [
        "SAY:",
        "- For the assessment you need a pencil, a rubber, a ruler and your",
        "  whiteboard for the practice.",
        "",
        "DO:",
        "- Click Assessment to open the paper. Print one per student.",
    ], label="Assessment")
    how_it_works(prs)
    for builder in (i_do_a1, i_do_a2, we_do_a1, we_do_a2, your_turn_a,
                    i_do_b1, i_do_b2, we_do_b, your_turn_b,
                    i_do_c1, i_do_c2, we_do_c, your_turn_c,
                    i_do_d, your_turn_d, check_slide):
        builder(prs)
    reflect_slide(
        prs,
        ["I can follow and give directions on a grid.",
         "I can find and name places with grid references.",
         "I can use coordinates and draw my own camp map with a key."],
        "Which part felt easiest? Which part will you practise next?",
        [
            "SAY:",
            "- Thumbs up, sideways or down for each one.",
            "- Turn and tell: which part felt easiest, and which will you",
            "  practise next?",
            "",
            "TEACHER NOTES:",
            "Self-assessment only. The marks come from the Answer Sheet.",
            "Now the papers are in, you can talk about what a map shows that a",
            "photo from the sky does not (names, a key, a grid).",
        ])
    return header


def build():
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)
    header = lesson(prs)
    F.link_overview(prs, [header])
    out = finish(prs, OUT_DIR, OUT_NAME, FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)
    copy_resources(OUT_DIR, {
        PAPER: "Camp Mapping Assessment.pdf",
        os.path.join(CAT_DIR, "Camp Mapping Answer Sheet.pdf"):
            "Camp Mapping Answer Sheet.pdf",
        os.path.join(CAT_DIR, "Camp Mapping Rubric.pdf"): "Camp Mapping Rubric.pdf",
    })
    return out


if __name__ == "__main__":
    build()
