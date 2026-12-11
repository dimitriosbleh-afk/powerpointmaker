"""
Session 1 - Map it: Maps from Above (Year 3/4, Term 4 Week 6).

Core: VC2M3SP02 - interpret and create two-dimensional representations of
familiar environments, locating key landmarks and objects relative to each other.
Floor: VC2M2SP02 - locate positions in a familiar space; follow a pathway.
Ceiling: VC2M5SP02 - describe position exactly enough for a peer to re-create a
plan from a list of instructions.

The session turns on two ideas: a map is a bird's-eye view whose pictures are
read with a key, and a position is only described well when the clue fits ONE
place. Hinge 1 checks "between"; Hinge 2 checks a clue that fits one place.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import _map_vis as M
from _map_vis import (
    BLACK, BLUE, CHALK, GREEN, RED, WHITE, answer_banner, capture, option_row,
    ring, rule_banner, step_at, textbox,
)
from _map_common import (
    built, hinge, organiser, reteach, review_slide, vocab_card, you_do_extension,
    you_do_map,
)

STEP_X = 6.75
WOOD = M.RGBColor(0xC8, 0xA2, 0x6B)
WOOD_EDGE = M.RGBColor(0x8A, 0x5A, 0x2B)
PALE = M.RGBColor(0xF4, 0xEE, 0xDF)

# The answers printed on the slides, checked against the map data.
M.check(M.place("park", "Picnic table") == (3, 0), "picnic table sits between")
M.check(M.place("park", "Playground") == (2, 0), "playground left of picnic")
M.check(M.walk("park", "A4", [("N", 3)]) == "A1", "gate up 3 is the big tree")
M.check(M.at("park", "A1") == "Big tree", "big tree at the top left")
M.check(M.at("school", "B4") == "Car park", "right of gate")
M.check(M.at("school", "A2") == "Tap", "above canteen")
M.check(M.at("school", "B2") == "Tree", "below library")


# ======================================================================================
# Daily Review - place value: expanded (factor) form and ordering to 10 000
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Expanded Form and Ordering",
        "Write each number in expanded form, or put it back together.",
        [
            {"q": "Expand 4362", "a": "4000 + 300 + 60 + 2"},
            {"q": "5 x 1000 + 7 x 10 + 3 x 1 = ?", "a": "5073"},
            {"q": "Factor form: 8204", "a": "8 x 1000 + 2 x 100 + 4 x 1"},
            {"q": "Smallest first: 7065, 7560, 6975", "a": "6975, 7065, 7560"},
        ],
        [
            "SAY:",
            "- Daily Review. Place value: expanded form and ordering.",
            "- Expanded form splits a number into the value of each digit.",
            "- Factor form shows each digit times its place: 4 x 1000.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval, not new teaching - keep it to 4 minutes.",
            "Number 4: order smallest to largest. Compare thousands first, then",
            "hundreds.",
            "",
            "WATCH FOR:",
            "- Number 2: boards showing 573. The zero holds the hundreds place.",
            "- Number 3: no tens, so there is no x 10 part.",
        ],
        question_size=24,
        answer_size=21,
    )


# ======================================================================================
# Launch - side view or top view?
# ======================================================================================

def side_view(sl, x, y, s=1.0):
    """A table seen from the side, with a cup and a book on it."""
    made = [M.box(sl, x, y + 1.30 * s, 3.60 * s, 0.18 * s, fill=WOOD, edge=WOOD_EDGE),
            M.box(sl, x + 0.20 * s, y + 1.48 * s, 0.16 * s, 1.00 * s, fill=WOOD,
                  edge=WOOD_EDGE),
            M.box(sl, x + 3.24 * s, y + 1.48 * s, 0.16 * s, 1.00 * s, fill=WOOD,
                  edge=WOOD_EDGE),
            M.box(sl, x + 0.70 * s, y + 0.62 * s, 0.56 * s, 0.68 * s,
                  fill=M.RGBColor(0xE7, 0x6F, 0x51), edge=CHALK,
                  kind=MSO_SHAPE.FLOWCHART_MANUAL_OPERATION),
            M.box(sl, x + 1.90 * s, y + 1.04 * s, 1.30 * s, 0.26 * s,
                  fill=M.RGBColor(0x45, 0x7B, 0x9D), edge=CHALK)]
    return made


def top_view(sl, x, y, s=1.0):
    """The same table from above: the cup is a circle, the book a rectangle."""
    return [M.box(sl, x, y, 3.60 * s, 2.10 * s, fill=WOOD, edge=WOOD_EDGE),
            M.box(sl, x + 0.62 * s, y + 0.70 * s, 0.70 * s, 0.70 * s,
                  fill=M.RGBColor(0xE7, 0x6F, 0x51), edge=CHALK, kind=MSO_SHAPE.OVAL),
            M.box(sl, x + 0.80 * s, y + 0.88 * s, 0.34 * s, 0.34 * s, fill=WHITE,
                  edge=CHALK, kind=MSO_SHAPE.OVAL),
            M.box(sl, x + 1.90 * s, y + 0.55 * s, 1.30 * s, 1.00 * s,
                  fill=M.RGBColor(0x45, 0x7B, 0x9D), edge=CHALK)]


def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: side_view(sl, 1.30, 2.40)
                    + [textbox(sl, 0.95, 5.15, 4.60, 0.50, "From the side",
                               size=22, bold=True, color=BLUE,
                               align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: top_view(sl, 7.30, 3.00)
                    + [M.pic(sl, "eye", "1F77B4", 8.75, 2.05, 0.70),
                       textbox(sl, 6.95, 5.15, 4.30, 0.50, "From above", size=22,
                               bold=True, color=GREEN, align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: textbox(
                sl, 0.95, 5.70, 11.40, 0.50,
                "From above, the cup is a circle and the book is a rectangle.",
                size=20, bold=True, color=CHALK, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: rule_banner(
                sl, 0.95, 6.30, 11.40,
                "A map shows a place from above: a bird's-eye view.", size=20,
                h=0.60)),
        ]

    return built(
        prs, "Side or Top?", "materials", draw,
        [
            "SAY:",
            "- Here is a table with a cup and a book, seen from the side.",
            "- Now imagine you are a bird flying over it, looking straight down.",
            "- From above, the cup looks like a circle. The book is a rectangle.",
            "- ASK: Turn and tell. What would our classroom look like from above?",
            "  20 sec. Turn and tell your partner.",
            "",
            "DO:",
            "- Hold a real cup and book above your head, then on the desk, so",
            "  students look down at them.",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - the side view.",
            "CLICK 2 - the view from above.",
            "CLICK 3 - what changed.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Comparing different views of a place (street view, aerial view) is the",
            "VC2M3SP02 elaboration. If this feels new for some students, that is",
            "okay - we build it from a classroom map.",
        ],
        prompt="The same table, two ways. What is different?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_birdseye(sl, cx, top, cw, ch):
    M.pic(sl, "eye", "1F77B4", cx - 1.65, top + 0.30, 0.62)
    M.line(sl, cx - 1.34, top + 1.00, cx - 1.34, top + 1.60, color=BLUE, width=2.5,
           arrow=True)
    top_view(sl, cx - 0.75, top + 0.42, 0.62)
    textbox(sl, cx - 2.10, top + 1.92, 4.20, 0.40, "looking straight down", size=15,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_landmark(sl, cx, top, cw, ch):
    M.box(sl, cx - 1.55, top + 0.22, 3.10, 1.58, fill=M.RGBColor(0xE6, 0xF1, 0xDC),
          edge=CHALK)
    M.pic(sl, "tree", "3F7D2B", cx - 1.30, top + 0.40, 1.00)
    M.pic(sl, "flag", "C0392B", cx + 0.35, top + 0.50, 0.85)
    textbox(sl, cx - 2.10, top + 1.92, 4.20, 0.40, "easy to spot, stays put",
            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Bird's-eye view. What you see looking straight down from above.",
    "- Landmark. Something easy to spot that stays in one place.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word.",
    "",
    "TEACHER NOTES:",
    "Key (the box that tells you what each picture means) is taught in the I Do",
    "with a classroom map.",
]


def vocab_birdseye(prs):
    return vocab_card(
        prs, "Bird's-eye view",
        "What a place looks like from straight above, like a bird flying over it.",
        ["A map of the room from above.", "Tables are rectangles."],
        ["A photo from the side.", "We see the table legs."],
        example_draw=lambda sl, x, y, w, h: top_view(sl, x + 0.85, y + 0.25),
        nonexample_draw=lambda sl, x, y, w, h: side_view(sl, x + 0.85, y + 0.05,
                                                         0.98),
        note_lines=[
            "SAY:",
            "- Bird's-eye view. Say it with me.",
            "- It is what you see looking straight down. A map is drawn this way.",
            "- Non-example: from the side we see the table legs. A map never shows",
            "  the legs, just the top.",
            "",
            "DO:",
            "- Students stand and look straight down at their own desk. What shape",
            "  is the top? Turn and tell.",
            "",
            "WATCH FOR:",
            "- Drawings that mix views: a table top with legs sticking out.",
        ])


def vocab_landmark(prs):
    def example(sl, x, y, w, h):
        M.box(sl, x + 0.40, y + 0.10, 4.50, 2.50, fill=M.RGBColor(0xE6, 0xF1, 0xDC),
              edge=CHALK)
        M.pic(sl, "tree", "3F7D2B", x + 0.80, y + 0.45, 1.40)
        M.pic(sl, "park", "C0392B", x + 3.00, y + 0.55, 1.20)
        textbox(sl, x + 0.50, y + 1.95, 2.10, 0.40, "Big tree", size=16, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, x + 2.65, y + 1.95, 1.90, 0.40, "Playground", size=16,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        M.pic(sl, "dog", "8A5A2B", x + 1.85, y + 0.25, 1.60)
        M.line(sl, x + 3.55, y + 1.05, x + 4.70, y + 1.05, color=RED, width=3.0,
               arrow=True)
        textbox(sl, x + 1.00, y + 2.00, 3.40, 0.40, "runs off", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Landmark",
        "Something big or easy to spot that stays in one place. It helps us find "
        "our way.",
        ["The big tree is a landmark.", "It is always there."],
        ["A dog is not a landmark.", "It moves around."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Landmark. Say it with me.",
            "- A landmark is easy to spot and stays in one place, so we can use it",
            "  to describe where other things are.",
            "- Non-example: a dog. It is easy to spot, but it moves. Tomorrow it",
            "  will be somewhere else.",
            "",
            "ASK: Name a landmark in our school. 10 sec.",
            "Turn and tell your partner. Cold call two students.",
            "EXPECT: the office, the big tree, the oval, the canteen.",
        ])


# ======================================================================================
# I Do - our classroom from above, read with a key
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        d = M.grid_map(sl, "classroom", 0.80, 2.50, 0.80, grid=False, labels=False)
        # Number the tables so the mid-model check can name them.
        for name, c, r, _, _ in M.MAPS["classroom"]["places"]:
            if name.startswith("Table"):
                M.dot_label(sl, d.x + c * d.cell + 0.62, d.y + r * d.cell + 0.18,
                            name[-1], fill=M.CHALK, d=0.28, size=12)
        return [
            capture(sl, lambda: M.map_key(sl, "classroom", 5.85, 2.10, 2.55,
                                          row_h=0.40, size=14))
            + step_at(sl, 8.65, 2.10, 1, "Read the key. Each picture is a thing "
                      "in the room.", w=3.00, size=16),
            capture(sl, lambda: [M.cell_ring(sl, d, 1, 3), M.cell_ring(sl, d, 0, 3)])
            + step_at(sl, 8.65, 3.05, 2, "The Bin is next to the Door.", w=3.00,
                      size=16),
            capture(sl, lambda: [M.cell_ring(sl, d, 5, 2, color=GREEN),
                                 M.cell_ring(sl, d, 5, 1), M.cell_ring(sl, d, 5, 3)])
            + step_at(sl, 8.65, 3.85, 3, "The Reading mat is between the "
                      "Computers and the Bookshelf.", w=3.00, size=16),
            capture(sl, lambda: [M.cell_ring(sl, d, 2, 0, color=GREEN)])
            + step_at(sl, 8.65, 4.95, 4, "The Teacher desk is below the "
                      "Whiteboard.", w=3.00, size=16),
            capture(sl, lambda: rule_banner(
                sl, 0.80, 6.30, 11.80, "Where is it? A landmark + a position word: "
                "next to, between, above, below, left of, right of.", size=17,
                h=0.62)),
        ]

    return built(
        prs, "I Do: A Classroom from Above", "teacher", draw,
        [
            "SAY:",
            "- This is a classroom from above. The whiteboard is at the top.",
            "- The pictures do not have names, so I use the key. The key tells me",
            "  what each picture means.",
            "- The bin is next to the door. Next to means right beside it.",
            "- The reading mat is between the computers and the bookshelf - one",
            "  on each side of it.",
            "- The teacher desk is below the whiteboard, on the map.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which landmark is close by? Then which position word fits?",
            "- Is the mat next to the computers? Yes - but between says more.",
            "",
            "CHECK (mid-model): before click 4 - boards: what is between Table 1",
            "and the Bin? Write it... chin it... show me. Expect Table 3.",
            "",
            "CLICK 1 - the key.",
            "CLICK 2 - next to.",
            "CLICK 3 - between.",
            "CLICK 4 - below.",
            "CLICK 5 - the position words.",
            "",
            "TEACHER NOTES:",
            "Success criteria 1 and 2. On a map, above and below mean up and down",
            "the page. Mid-model answer: Table 3 is below Table 1 and above the Bin.",
            "The small numbers on the tables are their names."
        ],
        prompt="Where is everything? Use the key, then a position word.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def park_map(sl, cell=0.84, x=0.75, y=2.25, **kw):
    return M.grid_map(sl, "park", x, y, cell, grid=False, **kw)


def hinge_1(prs):
    options = [("A", "Ducks"), ("B", "Picnic table"), ("C", "Sandpit"),
               ("D", "Bin")]

    def draw(sl):
        d = park_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=22, x0=6.15,
                         step=3.10, w=2.95)
        option_row(sl, options[2:], y=3.20, h=0.80, size=22, x0=6.15, step=3.10,
                   w=2.95)
        return [
            capture(sl, lambda: [ring(sl, top[1][0], top[1][1], 3.15, 0.98)]
                    + answer_banner(sl, 6.15, 4.15, 6.05, "B - the Picnic table",
                                    size=24, h=0.62)),
            capture(sl, lambda: [M.cell_ring(sl, d, 3, 0, color=GREEN),
                                 M.cell_ring(sl, d, 2, 0, color=BLUE),
                                 M.box(sl, d.x + 4 * d.cell + 0.03, d.y + 0.03,
                                       2 * d.cell - 0.06, 2 * d.cell - 0.06,
                                       fill=None, edge=BLUE, width=4.0)]
                    + [textbox(sl, 6.15, 4.85, 6.05, 0.80,
                               ["Playground on one side, Pond on the other.",
                                "The Picnic table is in the middle."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Between the Pond and the Playground?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Next to one, not between both",
        "Students who choose A find a place next to the Pond and stop. Between "
        "means in the middle of two places, with one on each side. Point to both "
        "first.",
        [
            "SAY:",
            "- What is between the Pond and the Playground?",
            "- Find both places first. Then look in the middle.",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the two places and the one in the middle.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "C (Sandpit) is next to the Playground only - the same mistake.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        d = park_map(sl, cell=0.90, x=0.95, y=2.40)
        M.cell_ring(sl, d, "C1", color=BLUE)
        M.box(sl, d.x + 4 * d.cell + 0.03, d.y + 0.03, 2 * d.cell - 0.06,
              2 * d.cell - 0.06, fill=None, edge=BLUE, width=4.0)
        M.cell_ring(sl, d, "D1", color=GREEN)
        textbox(sl, 6.85, 2.30, 5.90, 2.80,
                ["1. One finger on the Playground.",
                 "2. One finger on the Pond.",
                 "3. Look in the middle: the Picnic table.",
                 "One place on each side = between."],
                size=21, bold=True, color=CHALK, space_after=12)
        answer_banner(sl, 6.85, 5.40, 5.90, "Between = in the middle of two",
                      size=24, h=0.66)

    return reteach(
        prs, "Between Means Both Sides",
        "Use two fingers: one on each place.",
        draw,
        [
            "SAY:",
            "- Between needs two places. One finger on the Playground, one finger",
            "  on the Pond.",
            "- Now look in the middle, under your fingers: the Picnic table.",
            "- Ducks are next to the Pond, but not next to the Playground. So the",
            "  Ducks are not between them.",
            "",
            "DO:",
            "- Students use two fingers on the screen or on the scaffold map.",
            "- Try next: what is between the Bin and the Shelter? Expect the BBQ.",
        ],
    )


# ======================================================================================
# We Do - position words on the park map; a clue that works
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        d = park_map(sl, cell=0.90, x=0.80, y=2.40)
        return [
            capture(sl, lambda: [M.cell_ring(sl, d, 2, 3, color=GREEN),
                                 M.cell_ring(sl, d, 1, 3), M.cell_ring(sl, d, 3, 3)])
            + step_at(sl, STEP_X, 2.20, 1, "I do: the Bin is between the Bike "
                      "rack and the BBQ.", w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: where is the Sandpit? Use a "
                    "position word.", w=4.80),
            capture(sl, lambda: [M.cell_ring(sl, d, 1, 0, color=GREEN)])
            + step_at(sl, STEP_X, 3.90, 3, "Between the Big tree and the "
                      "Playground.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: what is just above the Gate?",
                    w=4.80),
            capture(sl, lambda: [M.cell_ring(sl, d, 0, 2, color=GREEN)])
            + step_at(sl, STEP_X, 5.60, 5, "The Tap. It is above the Gate, below "
                      "the Big tree.", w=4.80),
        ]

    return built(
        prs, "We Do: Where Is It?", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first one. The Bin is between the Bike rack and the",
            "  BBQ - one on each side.",
            "- ASK: Where is the Sandpit? Use a position word. 15 sec.",
            "  Write it... chin it... show me.",
            "  EXPECT: between the Big tree and the Playground.",
            "  ACCEPT: next to the Big tree, next to the Playground.",
            "- ASK: What is just above the Gate? 10 sec. Write it... chin it...",
            "  show me. EXPECT: the Tap.",
            "",
            "DO:",
            "- Cold call after the Sandpit: How do you know? Then bounce: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - the Bin, done by the teacher.",
            "CLICK 2 - students describe the Sandpit.",
            "CLICK 3 - the Sandpit.",
            "CLICK 4 - students find what is above the Gate.",
            "CLICK 5 - the Tap.",
            "",
            "TEACHER NOTES:",
            "Faded worked example. Feedback names the strategy: You found both",
            "landmarks first, then looked in the middle.",
        ],
        prompt="Wattle Park from above. Describe where things are.",
    )


def we_do_2(prs):
    def draw(sl):
        d = park_map(sl, cell=0.90, x=0.80, y=2.40)
        return [
            capture(sl, lambda: [M.cell_ring(sl, d, 1, 3, color=RED),
                                 M.cell_ring(sl, d, 3, 3, color=RED)])
            + step_at(sl, STEP_X, 2.20, 1, "Clue: next to the Bin. It fits the "
                      "Bike rack AND the BBQ. Too many!", w=4.80),
            capture(sl, lambda: [M.cell_ring(sl, d, 1, 3, color=GREEN)])
            + step_at(sl, STEP_X, 3.05, 2, "Better: between the Gate and the Bin. "
                      "Only the Bike rack fits.", w=4.80),
            step_at(sl, STEP_X, 3.90, 3, "Boards: write a clue that finds only the "
                    "Shelter.", w=4.80),
            capture(sl, lambda: [M.cell_ring(sl, d, 4, 3, color=GREEN)])
            + step_at(sl, STEP_X, 4.75, 4, "e.g. between the BBQ and the Tree, or "
                      "just right of the BBQ.", w=4.80),
            capture(sl, lambda: rule_banner(
                sl, 0.80, 6.25, 11.80, "A good clue: a landmark + a position word "
                "that fits ONE place.", size=19, h=0.62)),
        ]

    return built(
        prs, "We Do: A Clue That Works", "whiteboard", draw,
        [
            "SAY:",
            "- A friend hid a ball and gave me the clue: next to the Bin.",
            "- That fits two places - the Bike rack and the BBQ. Confusing!",
            "- Between the Gate and the Bin fits only one place: the Bike rack.",
            "- ASK: Write a clue that finds only the Shelter. 30 sec.",
            "  Write it... chin it... show me.",
            "  EXPECT: between the BBQ and the Tree / just right of the BBQ.",
            "",
            "DO:",
            "- Partners swap boards: does the clue fit ONE place? Thumbs up or down.",
            "- Cold call a pair with a thumbs down: What made it confusing?",
            "",
            "CLICK 1 - a clue that fits two places.",
            "CLICK 2 - a clue that fits one.",
            "CLICK 3 - students write a clue.",
            "CLICK 4 - example clues.",
            "CLICK 5 - the rule.",
            "",
            "TEACHER NOTES:",
            "Swapping clues and giving feedback on what was helpful and confusing",
            "is the VC2M3SP02 elaboration. Success criterion 2.",
        ],
        prompt="A friend hid a ball. Which clue helps you find it?",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "near the Gate"), ("B", "next to the Bin"),
               ("C", "between Gate and Bin"), ("D", "below the Sandpit")]

    def draw(sl):
        d = park_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=17, x0=6.15,
                         step=3.10, w=2.95)
        low = option_row(sl, options[2:], y=3.20, h=0.80, size=17, x0=6.15,
                         step=3.10, w=2.95)
        return [
            capture(sl, lambda: [ring(sl, low[0][0], low[0][1], 3.15, 0.98)]
                    + answer_banner(sl, 6.15, 4.15, 6.05, "C - between Gate and Bin",
                                    size=22, h=0.62)),
            capture(sl, lambda: [M.cell_ring(sl, d, 1, 3, color=GREEN),
                                 M.cell_ring(sl, d, 3, 3, color=RED)]
                    + [textbox(sl, 6.15, 4.85, 6.05, 0.80,
                               ["Only C fits one place.",
                                "Next to the Bin also fits the BBQ."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which clue finds ONLY the Bike rack?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "A clue that fits two places",
        "Students who choose B check the clue fits the Bike rack, then stop. They "
        "do not check if it fits anywhere else. The BBQ is next to the Bin too.",
        [
            "SAY:",
            "- Which clue finds ONLY the Bike rack?",
            "- Test each clue: does it fit the Bike rack? Does it fit anything else?",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the Bike rack, and the BBQ that B also fits.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose C: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "A fits the Tap and the Bike rack; D fits the Tree and the Bike rack.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        d = park_map(sl, cell=0.90, x=0.95, y=2.40)
        M.cell_ring(sl, d, "C4", color=BLUE)
        M.cell_ring(sl, d, "B4", color=RED)
        M.cell_ring(sl, d, "D4", color=RED)
        textbox(sl, 6.85, 2.30, 5.90, 2.80,
                ["Clue: next to the Bin.",
                 "1. Find the Bin.",
                 "2. Check every side: Bike rack? Yes. BBQ? Yes.",
                 "3. Two places fit. Add a second landmark:",
                 "between the Gate and the Bin."],
                size=20, bold=True, color=CHALK, space_after=8)
        answer_banner(sl, 6.85, 5.50, 5.90, "Test it: does it fit ONE place?",
                      size=23, h=0.66)

    return reteach(
        prs, "Test the Clue",
        "A clue must fit one place only. Check every side.",
        draw,
        [
            "SAY:",
            "- Here is a clue: next to the Bin. Let us test it.",
            "- Left of the Bin: the Bike rack. Does it fit? Yes. Right of the Bin:",
            "  the BBQ. Does it fit? Yes. Two places - too many.",
            "- Add a second landmark: between the Gate and the Bin. Now only the",
            "  Bike rack fits.",
            "",
            "DO:",
            "- Students point to every place the clue could fit before they agree.",
            "- Try next: test 'next to the BBQ'. Expect three places: the Bin,",
            "  the Shelter and a Tree - so add a landmark.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

YOU_DO_PARTS = [
    dict(tier="mild", label="Part 1", blurb="Find it",
         steps=["First, find the place.", "Next, look beside it.",
                "Then, name it."],
         example=["Right of the Office?", "The Library."],
         questions=[("Just right of the Gate?", "Car park"),
                    ("Just above the Canteen?", "Tap"),
                    ("Just below the Library?", "Tree")]),
    dict(tier="warm", label="Part 2", blurb="Between",
         steps=["First, find both places.", "Next, look in the middle.",
                "Then, name it."],
         example=["Canteen and Playground?", "The Bins."],
         questions=[("Library and Art room?", "Garden"),
                    ("Office and Garden?", "Library"),
                    ("Car park and Oval?", "Bike shed")]),
    dict(tier="warm", label="Part 3", blurb="Clues",
         steps=["First, pick a landmark.", "Next, add where it is.",
                "Then, check: one place?"],
         example=["Tap: below the Office,", "above the Canteen."],
         questions=[("Write a clue for the Gym.", "e.g. right of Music room"),
                    ("Next to a Tree: a good clue?", "No - it fits lots of places"),
                    ("Write a clue: Lunch tables.", "e.g. below the Garden")]),
]

M.check(M.at("school", "C1") == "Garden", "between library and art room")
M.check(M.at("school", "B1") == "Library", "between office and garden")
M.check(M.at("school", "C4") == "Bike shed", "between car park and oval")
M.check(M.at("school", "B3") == "Bins", "worked example bins")


def you_do_1(prs):
    return you_do_map(
        prs, "Your Turn (1 of 2): Our School Yard", "school", YOU_DO_PARTS,
        grid=False,
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every question uses the school yard map on the left.",
            "- Write a full sentence for Part 2: The Garden is between ...",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A or C in Hinge 1, or B in Hinge 2.",
            "- Print the Enabling Scaffold for students who need the map on paper",
            "  with the first answers started.",
            "- Feedback names the step: You found both places first, then looked",
            "  in the middle.",
            "",
            "TEACHER NOTES:",
            "Part 1: (a) Car park (b) Tap (c) Tree.",
            "Part 2: (d) Garden (e) Library (f) Bike shed.",
            "Part 3: (g) e.g. just right of the Music room. (h) No - it fits the",
            "Library, Tap, Lunch tables, Bins and Music room. (i) e.g. below the",
            "Garden, or just right of the Tree. Accept any clue that fits ONE place.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- Part 3 clues that fit two places. Ask: does it fit anywhere else?",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    cell = 0.78
    gx, gy = x + 0.10, y + 0.15
    for i in range(4):
        M.line(sl, gx + i * cell, gy, gx + i * cell, gy + 3 * cell, color=CHALK,
               width=1.5)
        M.line(sl, gx, gy + i * cell, gx + 3 * cell, gy + i * cell, color=CHALK,
               width=1.5)
    M.pic(sl, "bed", "6B4F9E", gx + 0.14, gy + 0.10, 0.50)
    M.pic(sl, "book", "1F77B4", gx + cell + 0.14, gy + 0.10, 0.50)
    M.pic(sl, "lightbulb", "B9770E", gx + cell + 0.14, gy + cell + 0.10, 0.50)
    textbox(sl, x + 2.62, y + 0.10, 2.60, 2.50,
            ["Bed: top-left corner.", "Desk: just right of", "the bed.",
             "Lamp: just below", "the desk."],
            size=14, bold=True, color=CHALK, space_after=3)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, draw a 3 x 3 plan.",
         "Next, place one thing for each clue.",
         "Then, check each clue fits ONE square."],
        _ex_extension,
        [
            ("Draw a 3 x 3 plan. Bed: bottom-right corner. Rug: the middle. "
             "Chair: just above the rug. Where is the chair?",
             "top row, middle square"),
            ("The plant is next to the rug. How many squares could that be? "
             "Write a clue that fits one.",
             "4 squares. e.g. just left of the rug"),
            ("Write 3 clues so a partner can draw your bedroom plan exactly. "
             "Swap and check.",
             "e.g. desk: top-right corner"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- A plan is a map of a room from above. Clues must be exact, so a",
            "  partner can draw the plan from the clues alone.",
            "- Look at the worked example: each clue fits one square.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) the top row, middle square (the rug is in the",
            "middle; just above it). (k) 4 squares - above, below, left and right",
            "of the rug (diagonals are not next to). Any clue that fits one",
            "square. (l) Open: the partner's plan must match.",
            "Level 5 descriptor VC2M5SP02: use directional language to describe",
            "position exactly. Coordinates arrive in the Session 2 extension.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- Clues like 'near the bed' - ask which square, exactly?",
        ],
        blurb="Level 5: exact clues",
        worked_heading="Worked example - a plan from clues",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Space: Maps from Above",
    header_notes=[
        "SAY:",
        "- This week is all about maps and grids.",
        "- Today: maps from above, and saying where things are.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 1 of 4. The foundation for the week: a map is a",
        "bird's-eye view read with a key, and a good position clue fits one place.",
        "A cup and a book for the Launch.",
        "There is no number fluency this week (PLC fluency skipped).",
        "",
        "PRIOR KNOWLEDGE: position words (next to, above, below). If shaky, use",
        "the re-teach slides and walk it in the classroom.",
        "",
        "DECISION POINTS: Hinge 1 (between), Hinge 2 (a clue that fits one place),",
        "Exit Ticket.",
    ],
    review_focus="Expanded Form and Ordering to 10 000",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk - about 4 minutes.",
    ],
    reviews=[daily_review],
    launch_title="Prior Knowledge: Side or Top?",
    launch_materials="A cup and a book; whiteboards",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your whiteboard.",
        "",
        "DO:",
        "- A cup and a book at the front.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 1)),
    intention="We are learning to read and describe maps of places we know.",
    criteria=["find a place on a map of a space I know.",
              "say where a landmark is, using words like next to and between.",
              "write a clue that finds just one place on a map."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: maps help us find places and tell friends where to go.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2SP02), so it is in reach for",
        "everyone.",
    ],
    word_a="Bird's-eye view",
    word_b="Landmark",
    mini_a=mini_birdseye,
    mini_b=mini_landmark,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_birdseye,
    vocab_b=vocab_landmark,
    explore_title="Maps from Above",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slide and the grid book - no printing needed.",
        "- Print the Enabling Scaffold for students who need the map on paper",
        "  with the first answers started. The Extension is optional.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Draw a cup on a plate from a bird's-eye view.",
                    "Write a clue for your desk in our classroom that finds only "
                    "one place."),
    exit_blanks=["My answer: ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 1. a small circle inside a bigger circle (no side view of the",
        "cup). 2. a landmark plus a position word that fits one desk only, e.g.",
        "next to the window, between the bin and Sam's desk.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by.",
        "",
        "SORT THE BOARDS for Session 2:",
        "- Both right: start Your Turn at Part 2.",
        "- Question 1 right only: re-teach a clue that fits one place.",
        "- Question 2 right only: re-teach the bird's-eye view with a real cup.",
        "- Neither: Part 1 with the Enabling Scaffold.",
    ],
    reflect_criteria=["I can find a place on a map.",
                      "I can say where a landmark is.",
                      "I can write a clue that finds one place."],
    reflect_question="Turn and talk: what makes a clue easy to follow? What will "
                     "you do next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: what makes a clue easy to follow?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: a landmark, a position word, and a check that it fits one",
        "place. Tomorrow we put a grid on the map so we can be even faster.",
    ],
)
