"""
Session 2 - Grid it: Grid References (Year 3/4, Term 4 Week 6).

Core: VC2M4SP03 - create and interpret grid reference systems using grid
references to locate and describe positions.
Floor: VC2M2SP02 - move positions by following directions (a 4 x 4 grid mat).
Ceiling: VC2M5SP02 - a grid coordinate system: lines numbered from 0, a point
written (across, up), compared with a grid reference that names a space.

The session turns on order: letter first (along the top), then number (down the
side). Hinge 1 checks the order; Hinge 2 checks that a move across changes the
letter, not the number.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import _map_vis as M
from _map_vis import (
    BLACK, BLUE, CHALK, GREEN, RED, WHITE, answer_banner, capture, option_row,
    ring, rule_banner, step_at, textbox,
)
from _map_common import (
    built, do_now_map, hinge, organiser, reteach, review_slide, vocab_card, you_do_extension,
    you_do_map,
)

STEP_X = 6.75
GREY = M.RGBColor(0xEE, 0xEE, 0xEE)

M.check(M.ref("show", "Horse ring") == "B3", "I Do horse ring")
M.check(M.ref("show", "Ice cream") == "C2", "launch ice cream")
M.check(M.ref("show", "First aid") == "D2", "hinge 1 first aid")
M.check(M.at("show", "B4") == "Prizes", "hinge 1 swapped option")
M.check(M.ref("show", "Stage") == "E1", "we do stage")
M.check(M.at("show", "A4") == "Car park", "we do A4")
M.check(M.walk("show", "C3", [("R", 1)]) == "D3", "hinge 2 move")
M.check(M.at("show", "D3") == "Burgers", "hinge 2 answer")
M.check(M.walk("mat", "A4", [("R", 2), ("U", 1)]) == "C3", "reteach mat")


# ======================================================================================
# Daily Review - algebra: unknowns in equivalent number sentences
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Balance the Number Sentence",
        "Both sides are equal. What number goes in the box?",
        [
            {"q": "6 + 8 = □ + 10", "a": "4"},
            {"q": "9 + 6 = 10 + □", "a": "5"},
            {"q": "19 + 7 = 20 + □", "a": "6"},
            {"q": "38 + 5 = □ + 40", "a": "3"},
        ],
        [
            "SAY:",
            "- Daily Review. Algebra: balance the number sentence.",
            "- The equals sign means both sides have the same value.",
            "- Number 3: 19 + 7. If I give 1 to the 19, it makes 20. The 7 becomes",
            "  6. So 20 + 6.",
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
            "Spaced retrieval of equivalence and partitioning (make a ten). Recall,",
            "not new teaching - keep it to 4 minutes.",
            "",
            "WATCH FOR:",
            "- Number 1: boards showing 14. The student wrote the answer to 6 + 8,",
            "  not the number that balances. Ask: what is 4 + 10?",
        ],
        question_size=26,
        answer_size=24,
    )


# ======================================================================================
# Do Now - Session 1 content, one item with an error to fix
# ======================================================================================

M.check(M.at("park", "D4") == "BBQ" and M.at("park", "E4") == "Shelter", "do now 1")
M.check(M.at("park", "F4") == "Tree" and M.at("park", "C4") == "Bin", "do now 2")


def do_now(prs):
    return do_now_map(
        prs, "Where Is It?", "park",
        [("What is just left of the Shelter?", "The BBQ."),
         ("Tom says: the Shelter is between the BBQ and the Bin. Fix it.",
          "Between the BBQ and the Tree. The Bin is 2 squares away.")],
        [
            "SAY:",
            "- Do Now. Wattle Park from Session 1. Answer on your whiteboard.",
            "- Number 2 has a mistake. Find it, then fix it.",
            "- Write it... chin it... show me.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the fix for number 2.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of this week's Session 1 (VTLM 2.0 Do Now): position",
            "words and a clue that fits one place. About 3 minutes.",
        ],
        grid=False)


# ======================================================================================
# Launch - find the ice cream, without and then with a grid
# ======================================================================================

def launch(prs):
    def draw(sl):
        d = M.grid_map(sl, "show", 1.20, 2.55, 0.76)
        return [
            capture(sl, lambda: textbox(
                sl, 6.40, 2.30, 6.40, 1.60,
                ["No grid: \"The Ice cream is right of the Gate, below the "
                 "Nursery, left of the First aid...\""],
                size=19, color=BLACK)),
            d.grid + capture(sl, lambda: textbox(
                sl, 6.40, 4.00, 6.40, 0.90,
                "Now put a grid over the map.", size=19, bold=True, color=BLUE)),
            capture(sl, lambda: [M.cell_ring(sl, d, "C2")]
                    + answer_banner(sl, 6.40, 4.90, 6.30, "With a grid: Ice cream "
                                    "is in C2", size=24, h=0.66)),
            capture(sl, lambda: rule_banner(
                sl, 6.40, 5.80, 6.30, "A grid helps us find places fast.", size=19,
                h=0.60)),
        ]

    return built(
        prs, "Find the Ice Cream!", "materials", draw,
        [
            "SAY:",
            "- Show Day! It is busy. Your friend says: meet me at the Ice cream.",
            "- Without a grid I have to say: right of the Gate, below the Nursery,",
            "  left of the First aid. That is a lot of words.",
            "- Now I put a grid over the map. The Ice cream is in C2. Two",
            "  characters. Fast!",
            "- ASK: Turn and tell. Why is C2 easier than all those words? 20 sec.",
            "",
            "DO:",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - describing the Ice cream with no grid.",
            "CLICK 2 - the grid goes over the map.",
            "CLICK 3 - C2.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Locating things in a bird's-eye picture first without, then with, a",
            "grid overlaid - and noticing how the grid pinpoints them - is the",
            "VC2M4SP03 elaboration.",
        ],
        prompt="Meet me at the Ice cream. Where is it?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_column(sl, cx, top, cw, ch):
    M.mini_grid(sl, cx - 0.85, top + 0.50, 3, 3, 0.52, col_band=1)
    textbox(sl, cx - 2.10, top + 2.15, 4.20, 0.40, "up and down: a letter", size=15,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_gridref(sl, cx, top, cw, ch):
    M.mini_grid(sl, cx - 0.85, top + 0.50, 3, 3, 0.52, ring_cell=(1, 2))
    textbox(sl, cx - 2.10, top + 2.15, 4.20, 0.40, "B3: letter, then number",
            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Column. A strip that goes straight up and down. Our columns have letters.",
    "- Grid reference. A letter and a number that name one square.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word.",
    "",
    "TEACHER NOTES:",
    "Row (across, with a number) is taught as the non-example of column.",
]


def vocab_column(prs):
    return vocab_card(
        prs, "Column",
        "A strip of squares that goes straight up and down. On our maps each "
        "column has a letter.",
        ["Column C goes up and down.", "It has a letter."],
        ["This is a row. It goes across.", "Each row has a number."],
        example_draw=lambda sl, x, y, w, h: M.mini_grid(sl, x + 1.45, y + 0.45, 4,
                                                        3, 0.70, col_band=2),
        nonexample_draw=lambda sl, x, y, w, h: M.mini_grid(sl, x + 1.45, y + 0.45,
                                                           4, 3, 0.70, row_band=1),
        note_lines=[
            "SAY:",
            "- Column. Say it with me.",
            "- A column goes up and down, like the columns that hold up a building.",
            "  Our columns have letters along the top.",
            "- Non-example: a row goes across. Our rows have numbers down the side.",
            "",
            "DO:",
            "- Arms up and down: column. Arms across: row. Call them out and",
            "  students show you.",
        ])


def vocab_gridref(prs):
    def example(sl, x, y, w, h):
        M.mini_grid(sl, x + 1.20, y + 0.45, 4, 3, 0.70, ring_cell=(2, 1))
        textbox(sl, x + 4.10, y + 0.95, 1.10, 0.60, "C2", size=32, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        M.mini_grid(sl, x + 1.20, y + 0.45, 4, 3, 0.70, ring_cell=(2, 1))
        textbox(sl, x + 4.10, y + 0.95, 1.10, 0.60, "2C", size=32, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Grid reference",
        "A letter and a number that name one square on a grid. Letter first, then "
        "number.",
        ["C2: column C, row 2.", "Letter first."],
        ["2C: the number came first.", "Always letter, then number."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Grid reference. Say it with me.",
            "- It names one square: the letter of its column, then the number of",
            "  its row. C2.",
            "- Non-example: 2C. Same square, wrong order. We always say the letter",
            "  first.",
            "",
            "ASK: Show me the grid reference of the red square. 10 sec.",
            "Write it... chin it... show me. EXPECT: C2.",
        ])


# ======================================================================================
# I Do - name the square
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        d = M.grid_map(sl, "show", 1.25, 2.55, 0.78)
        return [
            capture(sl, lambda: [M.cell_ring(sl, d, "B3")])
            + step_at(sl, STEP_X, 2.20, 1, "Find the place: the Horse ring.",
                      w=4.80),
            capture(sl, lambda: [M.column_band(sl, d, "B")])
            + step_at(sl, STEP_X, 3.05, 2, "Go up to the top. Its letter is B.",
                      w=4.80),
            capture(sl, lambda: [M.row_band(sl, d, 3)])
            + step_at(sl, STEP_X, 3.90, 3, "Go across to the side. Its number is "
                      "3.", w=4.80),
            capture(sl, lambda: answer_banner(sl, STEP_X, 4.80, 6.10,
                                              "Horse ring: B3", size=30, h=0.72))
            + step_at(sl, STEP_X, 5.70, 4, "Letter first, then number: B3.",
                      w=4.80),
        ]

    return built(
        prs, "I Do: Name the Square", "teacher", draw,
        [
            "SAY:",
            "- Watch me name the square for the Horse ring.",
            "- First I find the place on the map. Here it is.",
            "- I run my finger up to the top. The letter there is B.",
            "- I run my finger across to the side. The number there is 3.",
            "- Letter first, then number. The Horse ring is in B3.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Letter or number first? Letter - along the top first.",
            "- Did I stay in the same column and the same row? Yes.",
            "",
            "CHECK (mid-model): before click 4 - boards: write the grid reference.",
            "Write it... chin it... show me. Expect B3.",
            "",
            "DO:",
            "- Trace the column and the row with your hand on the board.",
            "",
            "CLICK 1 - find the place.",
            "CLICK 2 - the column and its letter.",
            "CLICK 3 - the row and its number.",
            "CLICK 4 - the grid reference.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. Same convention as the Week 7 Camp CAT: letters",
            "across the top, numbers down the side.",
        ],
        prompt="What is the grid reference for the Horse ring?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_map(sl):
    return M.grid_map(sl, "show", 1.10, 2.10, 0.70)


def hinge_prompt(sl):
    textbox(sl, 6.15, 1.62, 6.10, 0.45, "Show me A, B, C or D on your whiteboard.",
            size=19, color=BLACK)


def hinge_1(prs):
    options = [("A", "D2"), ("B", "B4"), ("C", "2D"), ("D", "D3")]

    def draw(sl):
        hinge_prompt(sl)
        d = hinge_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=30, x0=6.15,
                         step=3.10, w=2.95)
        option_row(sl, options[2:], y=3.20, h=0.80, size=30, x0=6.15, step=3.10,
                   w=2.95)
        return [
            capture(sl, lambda: [ring(sl, top[0][0], top[0][1], 3.15, 0.98)]
                    + answer_banner(sl, 6.15, 4.15, 6.05, "A - D2", size=26, h=0.62)),
            capture(sl, lambda: [M.column_band(sl, d, "D"), M.row_band(sl, d, 2),
                                 M.cell_ring(sl, d, "D2")]
                    + [textbox(sl, 6.15, 4.85, 6.05, 0.80,
                               ["Up to the top: D. Across to the side: 2.",
                                "Letter first: D2."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Grid reference for the First aid?",
        None,
        draw,
        "Swapping the jobs of the letter and the number",
        "Students who choose B swap the jobs: they use the 2 for the column (B) and "
        "D's place in the alphabet (4) for the row. Letter first, along the top.",
        [
            "SAY:",
            "- What is the grid reference for the First aid?",
            "- Letter first, then number.",
            "- Write the letter of your answer. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs and Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the column, the row and the square.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose A: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "C (2D) is the right square written number first - fix the order.",
            "D (D3) slipped one row down: keep your finger in the row.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        d = M.grid_map(sl, "mat", 1.55, 2.60, 0.95)
        M.path_segments(sl, d, "A4", [("R", 2), ("U", 1)])
        M.cell_ring(sl, d, "C3", color=GREEN)
        textbox(sl, 6.40, 2.30, 6.30, 2.70,
                ["Start on the star: A4.",
                 "Move 2 right: A4 to C4.",
                 "The letter changed. The number stayed 4.",
                 "Move 1 up: C4 to C3. Now the number changed."],
                size=21, bold=True, color=CHALK, space_after=12)
        answer_banner(sl, 6.40, 5.30, 6.30, "Right or left: new letter", size=26,
                      h=0.66)

    return reteach(
        prs, "Across Changes the Letter",
        "Watch which part of the grid reference changes.",
        draw,
        [
            "SAY:",
            "- A grid mat, like the one on our floor. Start on the star: A4.",
            "- 2 right - jump 1, jump 2. Look up: the letter is now C. The number",
            "  is still 4. A move across changes the letter.",
            "- 1 up. Look across: the number is now 3. A move up or down changes",
            "  the number. We are in C3.",
            "",
            "DO:",
            "- If you taped a 4 x 4 grid on the floor, walk it with a student.",
            "- Try next: start on the star, 3 right, 2 up. Expect D2.",
        ],
    )


# ======================================================================================
# We Do - find it, name it; grids are everywhere
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        d = M.grid_map(sl, "show", 1.25, 2.55, 0.78)
        return [
            capture(sl, lambda: [M.cell_ring(sl, d, "C2", color=GREEN)])
            + step_at(sl, STEP_X, 2.20, 1, "I do: Ice cream. Column C, row 2: C2.",
                      w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: name the Stage's square.",
                    w=4.80),
            capture(sl, lambda: [M.cell_ring(sl, d, "E1", color=GREEN)])
            + step_at(sl, STEP_X, 3.90, 3, "The Stage is in E1.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: what is in A4?", w=4.80),
            capture(sl, lambda: [M.cell_ring(sl, d, "A4", color=GREEN)])
            + step_at(sl, STEP_X, 5.60, 5, "A4 is the Car park. Letter, then "
                      "number - both ways.", w=4.80),
        ]

    return built(
        prs, "We Do: Find It, Name It", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first one. Ice cream: up to the top, C. Across to the",
            "  side, 2. C2.",
            "- ASK: Name the Stage's square. 10 sec. Write it... chin it... show",
            "  me. EXPECT: E1.",
            "- Now backwards. ASK: What is in A4? 10 sec. Write it... chin it...",
            "  show me. EXPECT: the Car park.",
            "",
            "DO:",
            "- Cold call after A4: How do you know? Then bounce: Do you agree? Add",
            "  one thing.",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - the Ice cream, done by the teacher.",
            "CLICK 2 - students name the Stage.",
            "CLICK 3 - E1.",
            "CLICK 4 - students find A4.",
            "CLICK 5 - the Car park.",
            "",
            "TEACHER NOTES:",
            "Both directions: place to reference, then reference to place.",
            "Feedback names the strategy: You went along the top first.",
        ],
        prompt="Show Day. Name the square, then find the square.",
    )


SHEET = [["Pet", "Room 4", "Room 5", "Total"],
         ["Dog", "6", "5", "11"],
         ["Cat", "4", "7", "11"],
         ["Fish", "3", "2", "5"],
         ["Bird", "1", "4", "5"]]
SHEET_X, SHEET_Y, HEAD_W, COL_W, ROW_H = 0.95, 2.40, 0.55, 1.25, 0.58


def sheet_cell(col, row):
    """Top-left of spreadsheet cell (col 0 = A, row 0 = row 1)."""
    return SHEET_X + HEAD_W + col * COL_W, SHEET_Y + ROW_H * (row + 1)


def spreadsheet(sl):
    M.box(sl, SHEET_X, SHEET_Y, HEAD_W, ROW_H, fill=GREY, edge=M.GRID_INK, width=0.75)
    for c in range(4):
        x = SHEET_X + HEAD_W + c * COL_W
        M.box(sl, x, SHEET_Y, COL_W, ROW_H, fill=GREY, edge=M.GRID_INK, width=0.75)
        textbox(sl, x, SHEET_Y, COL_W, ROW_H, "ABCD"[c], size=18, bold=True,
                color=BLUE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    for r, row in enumerate(SHEET):
        y = SHEET_Y + ROW_H * (r + 1)
        M.box(sl, SHEET_X, y, HEAD_W, ROW_H, fill=GREY, edge=M.GRID_INK, width=0.75)
        textbox(sl, SHEET_X, y, HEAD_W, ROW_H, str(r + 1), size=18, bold=True,
                color=BLUE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        for c, value in enumerate(row):
            x = SHEET_X + HEAD_W + c * COL_W
            M.box(sl, x, y, COL_W, ROW_H, fill=WHITE, edge=M.GRID_INK, width=0.75)
            textbox(sl, x, y, COL_W, ROW_H, value, size=18, bold=r == 0,
                    color=BLACK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def sheet_ring(sl, ref_, color=GREEN):
    col, row = M.cell_of(ref_)
    x, y = sheet_cell(col, row)
    return M.box(sl, x + 0.03, y + 0.03, COL_W - 0.06, ROW_H - 0.06, fill=None,
                 edge=color, width=4.0)


M.check(SHEET[2][1] == "4", "spreadsheet B3")
M.check(SHEET[1][2] == "5", "spreadsheet C2")
M.check(SHEET[3][0] == "Fish", "spreadsheet A4")


def we_do_2(prs):
    def draw(sl):
        spreadsheet(sl)
        return [
            capture(sl, lambda: [sheet_ring(sl, "B3")])
            + step_at(sl, STEP_X, 2.20, 1, "I do: cell B3 holds 4. Room 4 has 4 "
                      "cats.", w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: what is in cell C2?", w=4.80),
            capture(sl, lambda: [sheet_ring(sl, "C2")])
            + step_at(sl, STEP_X, 3.90, 3, "C2 holds 5. Room 5 has 5 dogs.",
                      w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: which cell holds Fish?", w=4.80),
            capture(sl, lambda: [sheet_ring(sl, "A4")])
            + step_at(sl, STEP_X, 5.60, 5, "A4. A spreadsheet is a grid too!",
                      w=4.80),
        ]

    return built(
        prs, "We Do: Grids Are Everywhere", "whiteboard", draw,
        [
            "SAY:",
            "- This is a spreadsheet: our class pet survey. It is a grid too.",
            "- Letters along the top, numbers down the side - just like our maps.",
            "- I do: cell B3. Up to B, across to 3. It holds 4.",
            "- ASK: What is in cell C2? 10 sec. Write it... chin it... show me.",
            "  EXPECT: 5.",
            "- ASK: Which cell holds Fish? 10 sec. Write it... chin it... show me.",
            "  EXPECT: A4.",
            "",
            "DO:",
            "- Cold call one student who wrote A4: How do you know?",
            "",
            "CLICK 1 - B3, done by the teacher.",
            "CLICK 2 - students find C2.",
            "CLICK 3 - C2 holds 5.",
            "CLICK 4 - students find Fish.",
            "CLICK 5 - A4.",
            "",
            "TEACHER NOTES:",
            "Recognising that a spreadsheet uses a grid reference system, and",
            "locating data in cells, is the VC2M4SP03 elaboration.",
        ],
        prompt="Our class pet survey. Find each cell.",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "C4"), ("B", "D3"), ("C", "B3"), ("D", "C2")]

    def draw(sl):
        hinge_prompt(sl)
        d = hinge_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=30, x0=6.15,
                         step=3.10, w=2.95)
        option_row(sl, options[2:], y=3.20, h=0.80, size=30, x0=6.15, step=3.10,
                   w=2.95)
        return [
            capture(sl, lambda: [ring(sl, top[1][0], top[1][1], 3.15, 0.98)]
                    + answer_banner(sl, 6.15, 4.15, 6.05, "B - D3, the Burgers",
                                    size=24, h=0.62)),
            capture(sl, lambda: [M.cell_ring(sl, d, "C3", color=BLUE)]
                    + [s for seg in M.path_segments(sl, d, "C3", [("R", 1)])
                       for s in seg]
                    + [textbox(sl, 6.15, 4.85, 6.05, 0.80,
                               ["Right or left changes the letter.",
                                "Up or down changes the number."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "From C3, go 1 square right. Where?",
        None,
        draw,
        "Changing the number for a move across",
        "Students who choose A change the number. A move right or left changes the "
        "letter (the column). A move up or down changes the number (the row).",
        [
            "SAY:",
            "- Start in C3. Move 1 square right. Where are you now?",
            "- Put your finger on C3 first. Then move.",
            "- Write the letter of your answer. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the move on the map.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criteria 1 and 2. Thumbs up, sideways or",
            "down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        d = M.grid_map(sl, "mat", 1.55, 2.60, 0.95, hide=("Start",))
        M.column_band(sl, d, "B")
        M.row_band(sl, d, 3)
        M.cell_ring(sl, d, "B3")
        textbox(sl, 6.40, 2.30, 6.30, 2.70,
                ["1. Finger on the place.",
                 "2. Slide up to the top: the letter, B.",
                 "3. Slide across to the side: the number, 3.",
                 "Letter first: B3."],
                size=21, bold=True, color=CHALK, space_after=12)
        answer_banner(sl, 6.40, 5.30, 6.30, "Letter first: B3", size=26, h=0.66)

    return reteach(
        prs, "Letter First, Then Number",
        "Name a square: up for the letter, across for the number.",
        draw,
        [
            "SAY:",
            "- Finger on the place. Slide up to the top: the letter is B.",
            "- Back to the place. Slide across to the side: the number is 3.",
            "- Letter first, then number: B3.",
            "",
            "DO:",
            "- Students use two fingers on the scaffold grid: one down the column,",
            "  one along the row.",
            "- Try next on the Show Day map: name the Fireworks, then the Nursery.",
            "  Expect F1, then C1.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

YOU_DO_PARTS = [
    dict(tier="mild", label="Part 1", blurb="Move it",
         steps=["First, find the start.", "Next, move the squares.",
                "Then, name the place."],
         example=["Gate, 1 right:", "the Info."],
         questions=[("Info, 1 down?", "Pizza"),
                    ("Pizza, 1 right, 1 down?", "Ice cream"),
                    ("Stage, 1 down, 1 right?", "Drinks")]),
    dict(tier="warm", label="Part 2", blurb="Name it",
         steps=["First, find the place.", "Next, read its letter.",
                "Then, read its number."],
         example=["Pizza: B, then 2.", "Pizza is in B2."],
         questions=[("Ice cream?", "C3"), ("First aid?", "F1"), ("Cakes?", "D4")]),
    dict(tier="warm", label="Part 3", blurb="Find it",
         steps=["First, find the letter.", "Next, find the number.",
                "Then, name the place."],
         example=["What is in D1?", "The Stage."],
         questions=[("What is in E3?", "Burgers"),
                    ("What is in A3?", "Bins"),
                    ("Meet me at the Fruit: where?", "F3")]),
]

M.check(M.walk("festival", "A1", [("R", 1)]) == "B1", "ex gate right")
M.check(M.at("festival", M.walk("festival", "B1", [("D", 1)])) == "Pizza", "a")
M.check(M.at("festival", M.walk("festival", "B2", [("R", 1), ("D", 1)]))
        == "Ice cream", "b")
M.check(M.at("festival", M.walk("festival", "D1", [("D", 1), ("R", 1)]))
        == "Drinks", "c")
for _name, _ref in (("Pizza", "B2"), ("Ice cream", "C3"), ("First aid", "F1"),
                    ("Cakes", "D4"), ("Stage", "D1"), ("Burgers", "E3"),
                    ("Bins", "A3"), ("Fruit", "F3")):
    M.check(M.ref("festival", _name) == _ref, _name)


def you_do_1(prs):
    return you_do_map(
        prs, "Your Turn (1 of 2): Food Festival", "festival", YOU_DO_PARTS,
        grid=True,
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every question uses the Food Festival map on the left.",
            "- Part 2: letter first, then number.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose B or C in Hinge 1, or A in Hinge 2.",
            "- Print the Enabling Scaffold for students who need the grid on paper",
            "  with the letters started for them.",
            "- Feedback names the step: You went along the top first - that is why",
            "  your letter is right.",
            "",
            "TEACHER NOTES:",
            "Part 1: (a) Pizza (b) Ice cream (c) Drinks.",
            "Part 2: (d) C3 (e) F1 (f) D4.",
            "Part 3: (g) Burgers (h) Bins (i) F3.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- Answers like 3C or 1F: right square, wrong order.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    g = M.coord_grid(sl, x + 0.45, y + 0.30, 5, 0.42,
                     points=[(3, 2, "P", M.RED), (1, 4, "Q", BLUE),
                             (4, 1, "R", BLUE)], size=12)
    ox, oy = g["origin"]
    M.line(sl, ox, oy, ox + 3 * 0.42, oy, color=M.PATH, width=3.0, arrow=True)
    M.line(sl, ox + 3 * 0.42, oy, ox + 3 * 0.42, oy - 2 * 0.42 + 0.08,
           color=M.PATH, width=3.0, arrow=True)
    textbox(sl, x + 2.95, y + 0.20, 2.30, 2.60,
            ["P is at (3, 2).", "Across 3,", "then up 2.",
             "The LINES are", "numbered from 0."],
            size=14, bold=True, color=CHALK, space_after=3)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, start at 0.",
         "Next, go across, then up.",
         "Then, write (across, up)."],
        _ex_extension,
        [
            ("Use the worked example grid. Write the coordinates of Q.",
             "(1, 4)"),
            ("Which point is at (4, 1)? Why is (1, 4) a different point?",
             "R. Across first: 4 across is not 1 across"),
            ("B3 names a square. (2, 3) names a point. How are they different?",
             "B3 is a space; (2, 3) is where 2 lines cross"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- This grid is different. The lines have numbers, starting at 0.",
            "- A point sits where two lines cross. We write it in brackets: across",
            "  first, then up. P is at (3, 2).",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) (1, 4). (k) R; (1, 4) is Q - the order matters,",
            "across first. (l) A grid reference names a square (a space); a",
            "coordinate names a point where two numbered lines cross.",
            "Level 5 descriptor VC2M5SP02: coordinates, written across then up, in",
            "brackets with a comma; comparing a reference with a coordinate system.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- Counting the squares instead of the lines, so (3, 2) lands one off.",
        ],
        blurb="Level 5: coordinates",
        worked_heading="Worked example - a coordinate point",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Space: Grid References",
    header_notes=[
        "SAY:",
        "- Yesterday we read maps from above.",
        "- Today we put a grid on the map, so we can find places fast.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 2 of 4. One new idea: the grid reference, letter",
        "first, then number. Session 3 moves along the grid with directions.",
        "Optional: masking tape for a 4 x 4 grid mat on the floor (re-teach 2).",
        "There is no number fluency this week (PLC fluency skipped).",
        "",
        "PRIOR KNOWLEDGE: reading a map and moving left, right, up and down. If",
        "shaky, use the grid mat re-teach.",
        "",
        "DECISION POINTS: Hinge 1 (letter first), Hinge 2 (a move across changes",
        "the letter), Exit Ticket.",
    ],
    review_focus="Unknowns in Equivalent Number Sentences",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Algebra: balance the number sentence.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk - about 4 minutes.",
    ],
    reviews=[daily_review, do_now],
    launch_title="Prior Knowledge: Find It Fast",
    launch_materials="Whiteboards; optional: a 4 x 4 grid taped on the floor",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your whiteboard.",
        "",
        "DO:",
        "- Optional: tape a 4 x 4 grid on the floor before class.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 2)),
    intention="We are learning to use grid references to name and find places "
              "on a map.",
    criteria=["move on a grid by following directions, like 2 right, 1 up.",
              "name a square with a grid reference, letter first, like B3.",
              "find a place from its grid reference and tell a friend where it is."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: street maps, show maps and spreadsheets all use grid",
        "  references to find things fast.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2SP02), so it is in reach for",
        "everyone.",
    ],
    word_a="Column",
    word_b="Grid reference",
    mini_a=mini_column,
    mini_b=mini_gridref,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_column,
    vocab_b=vocab_gridref,
    explore_title="Grid References",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slide and the grid book - no printing needed.",
        "- Print the Enabling Scaffold for students who need the grid on paper",
        "  with the letters started. The Extension is optional.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_2,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_1,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Sam writes 1E for a square. Is he right? Fix it.",
                    "A spreadsheet cell is in column C, row 4. Write its name."),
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
        "Answers: 1. No - letter first: E1. 2. C4.",
        "",
        "WATCH FOR:",
        "- Question 1 is the one to sort by.",
        "",
        "SORT THE BOARDS for Session 3:",
        "- Both right: start Your Turn at Part 2.",
        "- Question 2 right only: re-teach letter first with two fingers.",
        "- Question 1 right only: re-teach column and row with the spreadsheet.",
        "- Neither: Part 1 with the Enabling Scaffold and the floor grid.",
    ],
    reflect_criteria=["I can move on a grid by following directions.",
                      "I can name a square with a grid reference.",
                      "I can find a place from its grid reference."],
    reflect_question="Turn and talk: how do you remember which comes first? What "
                     "will you do next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how do you remember which comes first?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: along the top, then down the side. Tomorrow we move along",
        "the grid with compass directions.",
    ],
)
