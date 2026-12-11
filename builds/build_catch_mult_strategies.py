"""
One CATCH session (Year 3/4 Numeracy): three written strategies for 2-digit x
1-digit multiplication - Box (area), Lattice and Vertical - each taught as an I Do
then a We Do, and one You Do slide that sends students to Google Classroom with
the steps and an example of every strategy.

The level comes from the teacher's Google Classroom questions (Math-Drills
"2-Digit by 1-Digit Multiplication", Hard): products up to 9 x 99. None of the
numbers below appear on that sheet.

    Box       I Do 34 x 6 = 204       We Do 47 x 3 = 141
    Lattice   I Do 67 x 8 = 536       We Do 38 x 7 = 266
              (the I Do renames along a diagonal, the We Do does not)
    Vertical  I Do 28 x 6 = 168       We Do 53 x 7 = 371
    You Do    34 x 6 = 204 worked all three ways, side by side

Students try each We Do on the We Do sheet (build_catch_mult_strategies_sheet.js),
then the teacher clicks through the steps to check. Renaming language only -
never "carry".

Usage:  python builds/build_catch_mult_strategies.py
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

from _catch_lib import (
    BLACK, BLUE, CALLOUT, CHALK, GREEN, ORANGE, RED, WHITE, ROOT, TEMPLATE, add_shape, capture,
    delete_slides, finish, li_sc_slide, notes, section_header, textbox, white_slide,
)
import _catch_frames as F
import _frac_vis as V
import _va_vis as VA
from _va_vis import alg_slide, mini_set_out, step_at

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Multiplication_Strategies")
OUT_NAME = "Session - Number_ Multiplication Strategies.pptx"
SHEET = "Resources/Multiplication Strategies We Do Sheet.pdf"

TERM_LINE = "Challenge     Term 4, 2026"
UNIT_LINE = "Session - Number: Multiplication Strategies"

STEP_X = 6.65
PROMPT_WE_DO = "Have a go on your We Do sheet. Then check each step with me."


# --------------------------------------------------------------------------------------
# The lattice
# --------------------------------------------------------------------------------------

def lattice(sl, x, y, cell, top, by, size=30):
    """A 1-row lattice for a 2-digit x 1-digit product.

    The top number's digits sit over the columns, `by` beside the row, and each
    square is cut by a diagonal from top right to bottom left (extended below
    the grid so the bands are easy to follow). Returns the shapes of the frame
    plus helpers that write a product into a square and an answer digit.
    """
    tops = str(top)
    n = len(tops)
    made = []
    for i in range(n):
        sq = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * cell, y, cell, cell)
        sq.fill.solid()
        sq.fill.fore_color.rgb = VA.PALE_BLUE if i % 2 == 0 else V.PALE_GREEN
        sq.line.color.rgb = BLACK
        sq.line.width = Pt(2)
        made.append(sq)
    for i in range(n):
        x0, y0 = x + (i + 1) * cell, y
        x1, y1 = x + i * cell - 0.30 * cell, y + cell + 0.30 * cell
        line = sl.shapes.add_connector(1, Inches(x0), Inches(y0), Inches(x1), Inches(y1))
        line.line.color.rgb = CHALK
        line.line.width = Pt(1.75)
        line.line.dash_style = 4  # dash
        made.append(line)
        made.append(textbox(sl, x + i * cell, y - 0.62, cell, 0.56, tops[i], size=size,
                            bold=True, color=BLUE, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.BOTTOM))
    made.append(textbox(sl, x + n * cell + 0.08, y, 0.60, cell, str(by), size=size,
                        bold=True, color=ORANGE, anchor=MSO_ANCHOR.MIDDLE))

    def product(i, value, digit_size=None):
        tens, ones = divmod(value, 10)
        ds = digit_size or int(size * 0.85)
        cx = x + i * cell
        return [
            textbox(sl, cx + 0.05 * cell, y + 0.04 * cell, 0.5 * cell, 0.46 * cell,
                    str(tens), size=ds, bold=True, color=BLACK, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE),
            textbox(sl, cx + 0.47 * cell, y + 0.50 * cell, 0.5 * cell, 0.46 * cell,
                    str(ones), size=ds, bold=True, color=BLACK, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE),
        ]

    def answer(band, digit):
        """band 0 = ones (under the last square), counting left; the top band
        exits on the left side of the grid."""
        if band < n:
            col = n - 1 - band
            return textbox(sl, x + col * cell + 0.20 * cell, y + cell + 0.06, 0.6 * cell,
                           0.55, digit, size=size, bold=True, color=GREEN,
                           align=PP_ALIGN.CENTER)
        return textbox(sl, x - 0.62, y + 0.08 * cell, 0.55, 0.55, digit, size=size,
                       bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def renamed(band, digit):
        """A small red renamed digit at the start of the next band."""
        if band < n:
            col = n - 1 - band
            return textbox(sl, x + col * cell + 0.04 * cell, y + cell - 0.36, 0.34, 0.34,
                           digit, size=int(size * 0.55), bold=True, color=RED)
        return textbox(sl, x - 0.40, y + 0.62 * cell, 0.34, 0.34, digit,
                       size=int(size * 0.55), bold=True, color=RED)

    return made, product, answer, renamed


# --------------------------------------------------------------------------------------
# Front matter, header, learning intention
# --------------------------------------------------------------------------------------

CURRICULUM = [
    ("Level 2", [
        "VC2M2N05: multiply and divide by one-digit numbers using repeated "
        "addition, equal grouping, arrays and partitioning to support a variety of "
        "calculation strategies.",
    ], ["I can use an array or groups to multiply."]),
    ("Level 3", [
        "VC2M3N05: multiply and divide one- and two-digit numbers, representing "
        "problems using number sentences, diagrams and arrays, and using a variety "
        "of calculation strategies.",
    ], ["I can split a 2-digit number into tens and ones to multiply."]),
    ("Level 4", [
        "VC2M4N06: develop efficient mental and written strategies and use "
        "appropriate digital tools for solving problems involving addition and "
        "subtraction, and multiplication and division where there is no "
        "remainder.",
        "VC2M4A02: recall and demonstrate proficiency with multiplication facts up "
        "to 10 × 10 and related division facts, and explain the patterns in "
        "these; extend and apply facts to develop efficient mental and written "
        "strategies for computation with larger numbers without a calculator.",
    ], ["I can use the box, lattice and vertical strategies to multiply a 2-digit "
        "number by a 1-digit number."]),
    ("Level 5", [
        "VC2M5N06: solve problems involving multiplication of larger numbers by "
        "one- or two-digit numbers, choosing efficient mental and written "
        "calculation strategies and using digital tools where appropriate; check "
        "the reasonableness of answers.",
    ], ["I can choose the most efficient strategy and check my answer."]),
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    notes(title, "Multiplication strategies: box, lattice and vertical. One session.")
    F.curriculum_slide(prs, CURRICULUM, [
        "TEACHER NOTES:",
        "Core is Level 3 and 4: three written strategies for 2-digit x 1-digit.",
        "Level 2 is the floor (arrays, groups). Level 5 is the ceiling (choose",
        "the most efficient strategy and check the answer is reasonable).",
    ], desc_size=10)


def header(prs):
    return section_header(prs, "Lesson", "Multiplication: Box, Lattice and Vertical", [
        "SAY:",
        "- Today we learn three ways to multiply a 2-digit number by a 1-digit",
        "  number: the box, the lattice and the vertical way.",
        "",
        "DO:",
        "- Print one We Do sheet per student (Resources). Students need a pencil.",
        "",
        "TEACHER NOTES:",
        "Shape of the lesson: Box I Do, Box We Do, Lattice I Do, Lattice We Do,",
        "Vertical I Do, Vertical We Do, then You Do on Google Classroom.",
        "About 8 minutes per strategy, 20 minutes for the You Do.",
    ])


def li_sc(prs):
    return li_sc_slide(
        prs,
        "We are learning to multiply a 2-digit number by a 1-digit number in three ways.",
        ["split a 2-digit number into tens and ones, like 34 = 30 + 4.",
         "use the box, lattice and vertical strategies to multiply.",
         "choose a strategy and check my answer."],
        [
            "SAY:",
            "- Read the learning intention with me.",
            "- Our first success criterion: split a 2-digit number into tens and",
            "  ones. 34 is 3 tens and 4 ones, or 30 and 4.",
            "- By the end, you choose the strategy that works best for you.",
            "",
            "CHECK: boards - split 58 into tens and ones. Write it... chin it...",
            "show me. Expect 50 and 8.",
        ])


# --------------------------------------------------------------------------------------
# Box (area) method
# --------------------------------------------------------------------------------------

def _box_steps(sl, tens, ones, by, ax, ay, aw, ah, sum_y, texts, blank=False):
    parts = {}

    def make():
        parts["p"] = VA.area_model(sl, ax, ay, aw, ah, tens, ones, by, size=30)
    frame_all = capture(sl, make)
    p = parts["p"]
    labels, products = p["labels"], p["products"]
    frame = [s for s in frame_all if s not in labels and s not in products]
    total = tens * by + ones * by
    summ = [textbox(sl, ax - 0.40, sum_y, aw + 0.80, 0.62,
                    "%d + %d = %d" % (tens * by, ones * by, total), size=30, bold=True,
                    color=GREEN, align=PP_ALIGN.CENTER)]
    first = labels + ([] if blank else frame)
    steps = [
        first + step_at(sl, STEP_X, 2.45, 1, texts[0]),
        products + step_at(sl, STEP_X, 3.65, 2, texts[1]),
        summ + step_at(sl, STEP_X, 4.85, 3, texts[2]),
    ]
    return frame, steps, total


def box_i_do(prs):
    def draw(sl):
        _, steps, _ = _box_steps(
            sl, 30, 4, 6, 1.45, 3.00, 4.60, 2.30, 5.60,
            ["Split 34 into 30 and 4. Draw a box for each part. Write 6 down the side.",
             "Multiply each part: 30 × 6 = 180 and 4 × 6 = 24.",
             "Add the parts: 180 + 24 = 204."])
        steps.append(capture(sl, lambda: V.answer_banner(
            sl, STEP_X, 6.00, 6.05, "34 × 6 = 204", size=26, h=0.62)))
        return steps

    return F.built(prs, "I Do: Box Method", "teacher", draw, [
        "SAY:",
        "- Watch me work out 34 times 6 the box way.",
        "- 34 is 3 tens and 4 ones, so I split it into 30 and 4. One box for each",
        "  part, and the 6 goes down the side.",
        "",
        "ASK first (before click 2): boards - 30 times 6? Write it... chin it...",
        "show me. Expect 180.",
        "",
        "SAY:",
        "- 30 times 6. I know 3 times 6 is 18, so 30 times 6 is 180.",
        "- 4 times 6 is 24. Now I add the parts: 180 and 24 is 204.",
        "",
        "THINK ALOUD:",
        "- Why 30 and not 3? The 3 in 34 is 3 tens, so it is 30.",
        "- Check it: 34 is about 30, and 30 times 6 is 180. 204 is close.",
        "",
        "DO:",
        "- Draw the box on the board as the slide builds.",
        "",
        "CLICK 1 - split 34, draw the box, write 6.",
        "CLICK 2 - multiply each part.",
        "CLICK 3 - add the parts.",
        "CLICK 4 - the answer.",
        "",
        "TEACHER NOTES:",
        "Success criteria 1 and 2. The box shows WHY the other two methods work:",
        "every one multiplies the tens and the ones, then adds.",
    ], prompt="34 × 6. Split, multiply each part, add.")


def box_we_do(prs):
    def draw(sl):
        frame, steps, _ = _box_steps(
            sl, 40, 7, 3, 1.45, 3.00, 4.60, 2.30, 5.60,
            ["Split 47 into 40 and 7. Write 3 down the side.",
             "Multiply each part: 40 × 3 = 120 and 7 × 3 = 21.",
             "Add the parts: 120 + 21 = 141."], blank=True)
        steps.append(capture(sl, lambda: V.answer_banner(
            sl, STEP_X, 6.00, 6.05, "47 × 3 = 141", size=26, h=0.62)))
        return steps

    return F.built(prs, "We Do: Box Method  -  47 × 3", "whiteboard", draw, [
        "SAY:",
        "- Your turn. 47 times 3, the box way, in the Box section of your We Do",
        "  sheet. The empty box is drawn for you.",
        "- Split, multiply each part, add. 2 minutes, then we check.",
        "",
        "DO:",
        "- Circulate. Look for 4 x 3 instead of 40 x 3 in the tens box.",
        "- After each click, students tick or fix that step on their sheet.",
        "",
        "CHECK: after click 2 - cold call: How do you know it is 120? Stem: I know",
        "it is 120 because ... Then bounce: Do you agree? Add one thing.",
        "",
        "CLICK 1 - split 47 and the 3.",
        "CLICK 2 - the two products.",
        "CLICK 3 - add the parts.",
        "CLICK 4 - the answer.",
        "",
        "TEACHER NOTES:",
        "A sheet showing 33 multiplied the tens digit as 4, not 40 (12 + 21).",
        "Re-teach with the place: the 4 in 47 is 4 tens.",
    ], prompt=PROMPT_WE_DO)


# --------------------------------------------------------------------------------------
# Lattice method
# --------------------------------------------------------------------------------------

LX, LY, LCELL = 2.05, 2.80, 1.65


def lattice_i_do(prs):
    def draw(sl):
        frame, product, answer, renamed = lattice(sl, LX, LY, LCELL, 67, 8)
        flag = []
        return [
            frame + step_at(sl, STEP_X, 2.05, 1, "Write 67 across the top and 8 down "
                            "the side. Draw a diagonal in each square."),
            product(0, 48) + step_at(sl, STEP_X, 2.80, 2, "6 × 8 = 48. Write 4 above "
                                     "the diagonal, 8 below."),
            product(1, 56) + step_at(sl, STEP_X, 3.55, 3, "7 × 8 = 56. Write 5 above, "
                                     "6 below."),
            [answer(0, "6")] + step_at(sl, STEP_X, 4.30, 4, "Add along each diagonal, "
                                       "starting at the bottom right: 6."),
            [answer(1, "3"), renamed(2, "1")]
            + V.rule_banner(sl, 0.95, 5.45, 4.90, "13 tens = 1 hundred and 3 tens",
                            size=16, h=0.50, colour=RED)
            + step_at(sl, STEP_X, 5.05, 5, "Next: 8 + 5 = 13. Write 3. Rename the 1 "
                      "into the next diagonal."),
            [answer(2, "5")] + step_at(sl, STEP_X, 5.80, 6, "Last: 4 + 1 = 5. Read "
                                       "down the left and along the bottom: 536."),
        ] + [capture(sl, lambda: V.answer_banner(
            sl, STEP_X, 6.48, 6.05, "67 × 8 = 536", size=24, h=0.48))]

    return F.built(prs, "I Do: Lattice Method", "teacher", draw, [
        "SAY:",
        "- Watch me work out 67 times 8 the lattice way.",
        "- 67 goes across the top, one digit per square. 8 goes down the side.",
        "  A diagonal cuts each square in half.",
        "- 6 times 8 is 48. Tens above the diagonal, ones below: 4 and 8.",
        "",
        "ASK first (before click 3): boards - 7 times 8? Write it... chin it...",
        "show me. Expect 56.",
        "",
        "SAY:",
        "- 7 times 8 is 56: 5 above, 6 below.",
        "- Now I add along each diagonal, starting at the bottom right. Just 6.",
        "- Next diagonal: 8 and 5 is 13. I write 3 and rename the 1 ten as 1",
        "  hundred, into the next diagonal.",
        "- Last diagonal: 4 and the renamed 1 is 5. I read it: 536.",
        "",
        "THINK ALOUD:",
        "- The 6 in 67 is really 60, so 48 here is really 480. The diagonals keep",
        "  the places lined up for me.",
        "- Check it: 67 is about 70, and 70 times 8 is 560. 536 is close.",
        "",
        "CLICK 1 - the grid, 67, 8 and the diagonals.",
        "CLICK 2 - 6 x 8 = 48.",
        "CLICK 3 - 7 x 8 = 56.",
        "CLICK 4 - first diagonal: 6.",
        "CLICK 5 - 8 + 5 = 13: write 3, rename 1.",
        "CLICK 6 - 4 + 1 = 5, read 536.",
        "CLICK 7 - the answer.",
        "",
        "TEACHER NOTES:",
        "Success criterion 2. Tens digit always above the diagonal - writing 48",
        "as 8 above, 4 below is the common slip.",
    ], prompt="67 × 8. Multiply into each square, then add along the diagonals.")


def lattice_we_do(prs):
    def draw(sl):
        frame, product, answer, renamed = lattice(sl, LX, LY, LCELL, 38, 7)
        return [
            product(0, 21) + step_at(sl, STEP_X, 2.20, 1, "3 × 7 = 21. Write 2 above "
                                     "the diagonal, 1 below."),
            product(1, 56) + step_at(sl, STEP_X, 3.05, 2, "8 × 7 = 56. Write 5 above, "
                                     "6 below."),
            [answer(0, "6")] + step_at(sl, STEP_X, 3.90, 3, "Bottom right diagonal: 6."),
            [answer(1, "6"), answer(2, "2")] + step_at(
                sl, STEP_X, 4.75, 4, "Next: 1 + 5 = 6. Last: 2. Read it: 266."),
        ] + [capture(sl, lambda: V.answer_banner(
            sl, STEP_X, 5.65, 6.05, "38 × 7 = 266", size=26, h=0.62))]

    return F.built(prs, "We Do: Lattice Method  -  38 × 7", "whiteboard", draw, [
        "SAY:",
        "- Your turn. 38 times 7, the lattice way, in the Lattice section of your",
        "  We Do sheet. The grid is drawn for you.",
        "- Multiply into each square, tens above the diagonal. Then add along the",
        "  diagonals from the bottom right. 2 minutes, then we check.",
        "",
        "DO:",
        "- Circulate. Look for tens and ones swapped inside a square.",
        "- After each click, students tick or fix that step.",
        "",
        "CHECK: after click 4 - cold call: Why do we start at the bottom right?",
        "Stem: We start there because ... (it is the ones). Bounce: Do you agree?",
        "",
        "CLICK 1 - 3 x 7 = 21.",
        "CLICK 2 - 8 x 7 = 56.",
        "CLICK 3 - first diagonal: 6.",
        "CLICK 4 - 1 + 5 = 6, then 2: read 266.",
        "CLICK 5 - the answer.",
        "",
        "TEACHER NOTES:",
        "No renaming here, so students meet the method cleanly. Early finishers:",
        "try 39 x 8 on the back (it renames: 312).",
    ], prompt=PROMPT_WE_DO)


# --------------------------------------------------------------------------------------
# Vertical (short) method
# --------------------------------------------------------------------------------------

def vertical_i_do(prs):
    return alg_slide(
        prs, "I Do: Vertical Method", "teacher",
        ["", "2", "8"], ["", "", "6"], "×",
        [
            {"ring": 2, "text": "Ones first: 8 × 6 = 48 ones."},
            {"ans": (2, "8"), "above": {1: "4"}, "flag": "48 ones = 4 tens, 8 ones",
             "text": "48 ones is 4 tens and 8 ones. Write 8. Rename the 4 tens."},
            {"ring": 1, "text": "Tens: 2 tens × 6 = 12 tens."},
            {"ans": [(1, "6"), (0, "1")], "flag": "16 tens = 1 hundred, 6 tens",
             "text": "Add the renamed 4 tens: 16 tens. Write 1 hundred, 6 tens."},
        ],
        "28 × 6 = 168",
        [
            "SAY:",
            "- Watch me work out 28 times 6 the vertical way. Line up the places.",
            "- Ones first: 8 times 6 is 48 ones.",
            "- 48 ones is 4 tens and 8 ones. I write the 8 and rename the 4 tens",
            "  at the top of the tens column.",
            "- Tens: 2 tens times 6 is 12 tens.",
            "",
            "ASK first (before click 4): boards - 12 tens and 4 renamed tens make",
            "how many tens? Write it... chin it... show me. Expect 16.",
            "",
            "SAY:",
            "- Add the 4 renamed tens: 16 tens.",
            "- 16 tens is 1 hundred and 6 tens. 168.",
            "",
            "THINK ALOUD:",
            "- Multiply first, THEN add the renamed tens. Not before.",
            "- Same as the box: 20 x 6 = 120 and 8 x 6 = 48. 120 + 48 = 168.",
            "- Check it: 28 is about 30, and 30 times 6 is 180. 168 is close.",
            "",
            "CLICK 1 - the ones.",
            "CLICK 2 - write 8, rename 4 tens.",
            "CLICK 3 - the tens.",
            "CLICK 4 - add the renamed tens, write 16.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. This is the quickest written way, and the one the",
            "Google Classroom sheet is set out in.",
        ],
        prompt="28 × 6. Multiply the ones, rename, then multiply the tens.",
    )


def vertical_we_do(prs):
    return alg_slide(
        prs, "We Do: Vertical Method  -  53 × 7", "whiteboard",
        ["", "5", "3"], ["", "", "7"], "×",
        [
            {"ring": 2, "text": "Ones: 3 × 7 = 21 ones."},
            {"ans": (2, "1"), "above": {1: "2"}, "flag": "21 ones = 2 tens, 1 one",
             "text": "Write 1. Rename the 2 tens."},
            {"ring": 1, "text": "Tens: 5 tens × 7 = 35 tens."},
            {"ans": [(1, "7"), (0, "3")], "flag": "37 tens = 3 hundreds, 7 tens",
             "text": "Add the renamed 2 tens: 37 tens. Write 3 hundreds, 7 tens."},
        ],
        "53 × 7 = 371",
        [
            "SAY:",
            "- Your turn. 53 times 7, the vertical way, in the Vertical section of",
            "  your We Do sheet. The columns are drawn for you.",
            "- Ones first, rename, then the tens. 2 minutes, then we check.",
            "",
            "DO:",
            "- Circulate. Look for the renamed 2 added BEFORE multiplying (5 + 2 = 7,",
            "  7 x 7 = 49 gives 491).",
            "- After each click, students tick or fix that step.",
            "",
            "CHECK: after click 4 - cold call: How do you know it is 37 tens? Stem: I",
            "know it is 37 tens because ... Bounce: Do you agree? Add one thing.",
            "",
            "CLICK 1 - the ones.",
            "CLICK 2 - write 1, rename 2 tens.",
            "CLICK 3 - the tens.",
            "CLICK 4 - add the renamed tens, write 37.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "A sheet showing 351 forgot the renamed tens; 3521 wrote both products",
            "side by side.",
        ],
        prompt=PROMPT_WE_DO,
    )


# --------------------------------------------------------------------------------------
# You Do - Google Classroom, with every strategy's steps and example
# --------------------------------------------------------------------------------------

def you_do(prs):
    sl = white_slide(prs, "You Do: Choose a Strategy", icon_name="gridbook")
    band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 1.32, 12.25, 0.66)
    band.fill.solid()
    band.fill.fore_color.rgb = CALLOUT
    band.line.fill.background()
    textbox(sl, 0.70, 1.36, 11.95, 0.58,
            "Go on Google Classroom, choose a strategy from today and practise.",
            size=24, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE)

    cols = [("Box", ["1. Split into tens and ones.", "2. Multiply each part.",
                     "3. Add the parts."]),
            ("Lattice", ["1. Draw the grid and diagonals.",
                         "2. Multiply into each square: tens above, ones below.",
                         "3. Add along the diagonals from the bottom right.",
                         "4. Read down the left, then along the bottom."]),
            ("Vertical", ["1. Multiply the ones. Rename.", "2. Multiply the tens.",
                          "3. Add the renamed tens."])]
    w, gap, top, h = 3.98, 0.16, 2.15, 4.75
    for i, (name, steps) in enumerate(cols):
        x = 0.55 + i * (w + gap)
        F.band_panel(sl, x, top, w, h, "warm", name, head_h=0.50)
        for shape in sl.shapes:
            if shape.has_text_frame and shape.text_frame.text == "Core  -  %s" % name:
                shape.text_frame.paragraphs[0].runs[0].text = name
        textbox(sl, x + 0.15, top + 0.60, w - 0.30, 1.30, steps, size=15, bold=True,
                color=CHALK, space_after=2)
        ey = top + 2.00
        if name == "Box":
            p = VA.area_model(sl, x + 0.95, ey + 0.42, 2.70, 1.05, 30, 4, 6, size=16)
            textbox(sl, x + 0.15, ey + 1.62, w - 0.30, 0.42, "180 + 24 = 204", size=18,
                    bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        elif name == "Lattice":
            frame, product, answer, renamed = lattice(sl, x + 1.30, ey + 0.72, 0.80,
                                                      34, 6, size=18)
            product(0, 18)
            product(1, 24)
            answer(0, "4")
            answer(1, "0")
            renamed(2, "1")
            answer(2, "2")
        else:
            mini_set_out(sl, x + 1.05, ey - 0.05, ["", "3", "4"], ["", "", "6"], "×",
                         above={1: "2"}, answer=["2", "0", "4"], scale=0.62)
        textbox(sl, x + 0.15, top + h - 0.55, w - 0.30, 0.45, "34 × 6 = 204", size=20,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn on Google Classroom. Choose ONE strategy from today and",
        "  practise it on the questions.",
        "- Stuck? Look here: the steps and an example of every strategy. Each",
        "  example is 34 times 6, and every strategy gets 204.",
        "",
        "DO:",
        "- 20 minutes. Leave this slide up while students work.",
        "- Circulate: start with students who needed a fix in the We Dos.",
        "- Steer students who chose the box to try the vertical way for their",
        "  last few questions. Strong students: check one answer with a second",
        "  strategy.",
        "",
        "TEACHER NOTES:",
        "The Classroom questions are 2-digit x 1-digit (up to 99 x 9). All three",
        "strategies multiply the tens and the ones, then add - say so when a",
        "student asks which one is right.",
    ]))
    return sl


def link_sheet(prs):
    """Link the We Do sheet from every We Do prompt line."""
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text == PROMPT_WE_DO:
                for run in shape.text_frame.paragraphs[0].runs:
                    run.hyperlink.address = SHEET


def build():
    prs = Presentation(TEMPLATE)
    front_matter(prs)
    header(prs)
    li_sc(prs)
    box_i_do(prs)
    box_we_do(prs)
    lattice_i_do(prs)
    lattice_we_do(prs)
    vertical_i_do(prs)
    vertical_we_do(prs)
    you_do(prs)
    link_sheet(prs)
    # A single session has no weekly overview (template slide 3).
    delete_slides(prs, [3])
    return finish(prs, OUT_DIR, OUT_NAME, 7, 52)


if __name__ == "__main__":
    build()
