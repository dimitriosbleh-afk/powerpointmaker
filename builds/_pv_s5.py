"""
Session 5 - Place Value All Together (Year 3/4, Term 4 Week 2).

The last session of the week is not new content. The explicit teaching revisits
the two moves students wobbled on - renaming across places, and comparing
decimals where the digit count misleads - and the core activity is application:
worded problems and open-ended tasks where students choose which of the week's
ideas to use.

Floor: VC2M2N01 / VC2M2N02 - ordering to 1000, and renaming.
Core: VC2M3N01, VC2M3N02, VC2M3N06 and VC2M4N01 all appear.
Ceiling: VC2M5N01 - comparing and ordering decimals past two places, and
justifying their place on a number line.
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, add_shape, capture, textbox,
)
import _pv_vis as V
from _pv_common import (
    built, hinge, reteach, review_slide, vocab_card, you_do_slide,
)

THTO = ["Th", "H", "T", "O"]
DEC = ["O", ".", "t", "h"]
FULL = ["Th", "H", "T", "O", ".", "t", "h"]


# ======================================================================================
# Daily Review - rounding in addition, and which rounding is best
# ======================================================================================

def _round_line(low, high, value):
    def draw(sl, x, y, w, h):
        V.rounding_line(sl, x + 0.35, y + h * 0.62, w - 0.70, low, high, value,
                        label_size=14)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Which Rounding Is Best?",
        "Round to the nearest ten, then add. Rounding one number up and one "
        "down usually gets you closest.",
        [
            {"q": "Round 62", "a": "60", "draw": _round_line(60, 70, 62)},
            {"q": "Round 29", "a": "30", "draw": _round_line(20, 30, 29)},
            {"q": "So 62 + 29 is about...", "a": "90   (60 + 30)"},
            {"q": "The real answer is 91. Which rounding was best?",
             "a": "one up, one down"},
        ],
        [
            "SAY:",
            "- Daily Review. Rounding to estimate an answer, like yesterday.",
            "- Round 62 to the nearest ten. Round 29.",
            "- One went down and one went up. Now add them.",
            "- The real answer is 91. How close were we?",
            "",
            "DO:",
            "- Ask what would have happened if both had been rounded up.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the estimate.",
            "CLICK 4 - which rounding was best.",
            "",
            "TEACHER NOTES:",
            "Both up gives 100, which is 9 out. One up and one down gives 90,",
            "which is 1 out. The errors cancel each other.",
            "",
            "WATCH FOR:",
            "- Students who round 29 down to 20. Point at the halfway mark.",
        ],
        question_size=16,
        answer_size=20,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, four digits, renaming across a zero
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Renaming Across a Zero"

FLUENCY_MODEL = dict(
    title="I Do: 8003 - 2564",
    icon_name="teacher",
    headers=THTO,
    top=["8", "0", "0", "3"],
    bottom=["2", "5", "6", "4"],
    steps=[
        {"ring": 3,
         "text": "Ones: 3 take away 4 is not enough, and both columns to the "
                 "left are zero."},
        {"above": {0: "7", 1: "10"}, "strike": [0],
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "8 thousands becomes 7 thousands and 10 hundreds."},
        {"above": {1: (1, "9"), 2: "10"}, "astrike": [(1, 0)],
         "flag": "Rename: 1 hundred becomes 10 tens.",
         "text": "10 hundreds becomes 9 hundreds and 10 tens."},
        {"above": {2: (1, "9"), 3: "13"}, "astrike": [(2, 0)], "strike": [3],
         "text": "10 tens becomes 9 tens and 13 ones."},
        {"ans": [(3, "9"), (2, "3"), (1, "4"), (0, "5")],
         "text": "Now subtract every column: 13-4, 9-6, 9-5, 7-2."},
    ],
    answer="8003 - 2564 = 5439",
    check="Check: 5439 + 2564 = 8003.",
    note_lines=[
        "SAY:",
        "- Last day on this one. Same chain, and by now you know it.",
        "- Ones: 3 take away 4. Not enough. Both columns to the left are zero.",
        "- Go to the thousands, then bring it back one column at a time.",
        "",
        "DO:",
        "- Ask a student to talk you through the chain before you click.",
        "",
        "CLICK 1 - the problem in the ones column.",
        "CLICK 2 - renaming a thousand.",
        "CLICK 3 - renaming a hundred.",
        "CLICK 4 - renaming a ten.",
        "CLICK 5 - subtracting every column.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Third day on this. Hand the explaining over to the class today - you",
        "should be clicking, not talking.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 5001 - 2736",
    icon_name="whiteboard",
    headers=THTO,
    top=["5", "0", "0", "1"],
    bottom=["2", "7", "3", "6"],
    steps=[
        {"ring": 3,
         "text": "Ones: 1 take away 6 is not enough, and both columns to the "
                 "left are zero."},
        {"above": {0: "4", 1: "10"}, "strike": [0],
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "5 thousands becomes 4 thousands and 10 hundreds."},
        {"above": {1: (1, "9"), 2: "10"}, "astrike": [(1, 0)],
         "flag": "Rename: 1 hundred becomes 10 tens.",
         "text": "10 hundreds becomes 9 hundreds and 10 tens."},
        {"above": {2: (1, "9"), 3: "11"}, "astrike": [(2, 0)], "strike": [3],
         "text": "10 tens becomes 9 tens and 11 ones."},
        {"ans": [(3, "5"), (2, "6"), (1, "2"), (0, "2")],
         "text": "Now subtract every column: 11-6, 9-3, 9-7, 4-2."},
    ],
    answer="5001 - 2736 = 2265",
    check="Check: 2265 + 2736 = 5001.",
    note_lines=[
        "SAY:",
        "- Your turn. Run the chain on your own this time.",
        "- Show every crossing out. Boards up when you have all four columns.",
        "",
        "DO:",
        "- 3 minutes. Do not prompt - this is the check on the week.",
        "",
        "CLICK 1 - the problem in the ones column.",
        "CLICK 2 - renaming a thousand.",
        "CLICK 3 - renaming a hundred.",
        "CLICK 4 - renaming a ten.",
        "CLICK 5 - subtracting every column.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Anyone still stuck at the first rename. Note their names - they need",
        "  this again next week, not more of it today.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: The Whole Week",
    worked=dict(
        headers=THTO,
        top=["9", "0", "0", "4"],
        bottom=["3", "4", "2", "7"],
        answer=["5", "5", "7", "7"],
        above={0: "8", 1: (1, "9"), 2: (1, "9"), 3: "14"},
        strikes=(0, 3),
        caption="9004 - 3427 = 5577",
        hints=[
            "Check every column before you subtract it.",
            "If the column to the left is zero, keep going left.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("93 - 47", "46"),
        ("602 - 348", "254"),
        ("4526 - 1837", "2689"),
        ("7003 - 2158", "4845"),
        ("8040 - 3576", "4464"),
        ("6000 - 1234", "4766"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. This set mixes everything from the week.",
        "- Some rename once, some rename across a zero. Read each one first.",
        "",
        "DO:",
        "- 10 minutes. Reveal the answers one at a time and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 3 has no zeros at all - a student who runs the long chain",
        "anyway has stopped reading the question.",
    ],
    footer="Read each one first. Not all of them need a long chain.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.chart_shapes(V.pv_chart(
                sl, 2.55, 2.30, FULL, rows=1,
                values=[["3", "4", "0", "6", ".", "2", "5"]], col_w=1.10,
                size=30, head_size=15))),
            capture(sl, lambda: V.rename_arrow(
                sl, 6.10, 3.90, 1.10, "ten times smaller each step",
                direction="right", size=16)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.00, 10.10,
                "One chart. It runs both ways from the ones place.", size=22,
                h=0.70)),
        ]

    return built(
        prs, "One Chart, Both Directions", "choral", draw,
        [
            "SAY:",
            "- Here is everything from this week in one chart.",
            "- Read it with me: three thousand four hundred and six, point two",
            "  five.",
            "- Find the ones place. Everything to the left is whole numbers.",
            "- Everything to the right is parts of one.",
            "- Every step to the right is ten times smaller. Every step left is",
            "  ten times bigger.",
            "",
            "DO:",
            "- Point at each column and have the class name it out loud.",
            "- Ask what the zero is doing before you move on.",
            "",
            "CLICK 1 - the whole chart.",
            "CLICK 2 - the ten-times relationship.",
            "CLICK 3 - the big idea of the week.",
            "",
            "TEACHER NOTES:",
            "This is a recall slide, not new content. Two minutes at most.",
        ],
        prompt="Everything from this week, in one chart. Read it with me.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_number_line(sl, cx, top, cw, ch):
    V.number_line(sl, cx - 1.85, top + 0.90, 3.70, 0, 1, 0.5, decimals=1,
                  label_size=15, minor=5)


def mini_order(sl, cx, top, cw, ch):
    V.compare_row(sl, cx - 1.85, top + 0.72, 3.70, ["0.4", "0.45", "0.5"],
                  size=17, h=0.62, gap=0.38)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words to finish the week. Read them with me.",
    "- Number line. A line where every number has one place it belongs.",
    "- Order. Putting numbers from smallest to largest.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Point at the small marks between 0 and 0.5 on the line.",
    "",
    "TEACHER NOTES:",
    "The number line is the tool that settles every decimal argument this week.",
    "Keep pointing back to it.",
]


def vocab_number_line(prs):
    def example(sl, x, y, w, h):
        V.number_line(sl, x + 0.45, y + 0.80, 4.40, 0, 1, 0.1, decimals=1,
                      label_size=13, minor=0)
        V.line_pointer(sl, x + 0.45, 4.40, y + 0.80, 0, 1, 0.7, "0.7")
        textbox(sl, x + 0.20, y + 1.50, 4.90, 0.44,
                "Every number has one place where it belongs.", size=15,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        made = []
        for i, (label, px) in enumerate((("0", 0.0), ("0.5", 0.28),
                                         ("0.7", 0.55), ("1", 1.0))):
            tx = x + 0.45 + px * 4.40
            V._line(sl, tx, y + 0.70, tx, y + 0.94, color=RED, width=2.5)
            textbox(sl, tx - 0.55, y + 0.98, 1.10, 0.36, label, size=14,
                    bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V._line(sl, x + 0.45, y + 0.82, x + 4.85, y + 0.82, color=RED,
                width=3.0)
        textbox(sl, x + 0.20, y + 1.50, 4.90, 0.66,
                "The marks are not evenly spaced, so the line does not show "
                "which number is bigger.", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Number line",
        "A number line shows numbers in order, with equal spaces between equal "
        "steps.",
        ["The steps from 0 to 1 are all the same size.",
         "0.7 belongs seven steps along, and nowhere else."],
        ["These marks are spaced unevenly.",
         "A line like this cannot tell you which number is bigger."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A number line shows numbers in order.",
            "- The steps have to be equal. Count them from 0 to 1 with me.",
            "- 0.7 goes seven steps along. There is only one place it can go.",
            "- Now the non-example. Are those steps equal?",
            "",
            "DO:",
            "- Draw an even line and an uneven one on the board and ask which",
            "  one you could trust.",
            "",
            "TEACHER NOTES:",
            "Equal spacing is the whole point. An unevenly marked line is a",
            "picture, not a number line.",
        ],
    )


def vocab_order(prs):
    def example(sl, x, y, w, h):
        V.compare_row(sl, x + 0.25, y + 0.60, 4.80,
                      ["0.4", "0.45", "0.5", "0.54"], size=19, h=0.66,
                      gap=0.42)
        textbox(sl, x + 0.20, y + 1.50, 4.90, 0.44,
                "Smallest to largest, using place value.", size=15, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        V.compare_row(sl, x + 0.25, y + 0.60, 4.80,
                      ["0.4", "0.5", "0.45", "0.54"], size=19, h=0.66,
                      gap=0.42)
        textbox(sl, x + 0.20, y + 1.50, 4.90, 0.66,
                "Ordered by how many digits each one has - so 0.45 has been "
                "put in the wrong place.", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Order",
        "To order numbers is to put them from smallest to largest. Compare the "
        "biggest place first, then work right.",
        ["Compare the tenths first: 4, 4, 5, 5.",
         "Where the tenths match, compare the hundredths."],
        ["Counting digits does not order decimals.",
         "0.45 is bigger than 0.4 but smaller than 0.5."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- To order is to put numbers smallest to largest.",
            "- Compare the biggest place first. Here that is the tenths.",
            "- If the tenths are the same, then look at the hundredths.",
            "- Now the non-example. What has gone wrong there?",
            "",
            "DO:",
            "- Write four decimals on cards and have students physically order",
            "  themselves holding them.",
            "",
            "TEACHER NOTES:",
            "This is the same rule as ordering whole numbers - biggest place",
            "first. Say that connection out loud.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    rows = [("1 574", "15 hundreds, 7 tens and 4 ones", "renaming left"),
            ("40 006", "4 tens of thousands and 6 ones", "the zeros hold"),
            ("0.25", "25 hundredths", "renaming right")]

    def draw(sl):
        steps = []
        for index, (number, rename, note) in enumerate(rows):
            y = 2.20 + index * 1.10

            def one(y=y, number=number, rename=rename, note=note):
                made = [textbox(sl, 1.10, y, 2.60, 0.72, number, size=30,
                                bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE)]
                made += V.rename_arrow(sl, 3.90, y + 0.20, 0.90, "",
                                       direction="right", size=13)
                made += V.rename_row(sl, 5.10, y + 0.02, [rename], size=19,
                                     box_w=4.70, box_h=0.68)
                made.append(textbox(sl, 10.05, y, 2.60, 0.72, note, size=17,
                                    bold=True, color=V.BLUE,
                                    anchor=MSO_ANCHOR.MIDDLE))
                return made

            steps.append(capture(sl, one))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.70, 10.10,
            "Renaming is the same move on both sides of the point.", size=21,
            h=0.66)))
        return steps

    return built(
        prs, "Three Ideas From This Week", "teacher", draw,
        [
            "SAY:",
            "- Monday. 1574 renamed as 15 hundreds, 7 tens and 4 ones.",
            "- Tuesday. 40 006 - and the zeros are holding two places open.",
            "- Thursday. 0.25 renamed as 25 hundredths.",
            "- Look at the first and the last. Same move, opposite directions.",
            "",
            "DO:",
            "- Ask the class to say each rename before you reveal it.",
            "",
            "CLICK 1 - renaming a whole number.",
            "CLICK 2 - the job of the zeros.",
            "CLICK 3 - renaming a decimal.",
            "CLICK 4 - what they have in common.",
            "",
            "TEACHER NOTES:",
            "This is deliberately a recall slide. If the class can supply all",
            "three before you click, the week has landed.",
        ],
        prompt="Three things from this week. Can you finish each one?",
    )


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                [textbox(sl, 0.95, 2.10, 11.45, 0.52,
                         "Which is bigger: 0.4 or 0.35?", size=26, bold=True,
                         color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: (
                V.hundredths_grid(sl, 2.20, 2.80, 1.90, shaded_tenths=4,
                                  shaded_hundredths=0, label="0.4")
                + V.hundredths_grid(sl, 5.00, 2.80, 1.90, shaded_tenths=3,
                                    shaded_hundredths=5, label="0.35"))),
            capture(sl, lambda: (
                V.number_line(sl, 7.90, 3.60, 4.60, 0.3, 0.5, 0.1, decimals=1,
                              label_size=14, minor=10)["axis"]
                + V.line_pointer(sl, 7.90, 4.60, 3.60, 0.3, 0.5, 0.4, "0.4")
                + V.line_pointer(sl, 7.90, 4.60, 3.60, 0.3, 0.5, 0.35, "0.35",
                                 color=V.BLUE))),
            capture(sl, lambda: V.answer_banner(
                sl, 2.20, 5.10, 8.80,
                "0.4 is bigger - it is 40 hundredths, and 0.35 is only 35.",
                size=21, h=0.66)),
        ]

    return built(
        prs, "Comparing Decimals: Count the Same Thing", "teacher", draw,
        [
            "SAY:",
            "- Which is bigger, 0.4 or 0.35? Do not answer yet.",
            "- Watch the grids. 0.4 fills four whole columns.",
            "- 0.35 fills three columns and five squares.",
            "- Now the number line. Where does each one sit?",
            "- 0.4 is 40 hundredths. 0.35 is 35 hundredths. Same unit, easy to",
            "  compare.",
            "",
            "DO:",
            "- Take a show of hands for 0.35 before you reveal the grids.",
            "- Say the renaming out loud: 0.4 is 40 hundredths.",
            "",
            "CLICK 1 - the question.",
            "CLICK 2 - both amounts on grids.",
            "CLICK 3 - both numbers on a number line.",
            "CLICK 4 - the answer and why.",
            "",
            "TEACHER NOTES:",
            "The move that settles every one of these is renaming both numbers",
            "to the same place. Say it as a rule: count the same thing.",
        ],
        prompt="Do not count digits. Rename both to the same place.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "4.06"), ("B", "4.6"), ("C", "4.006"), ("D", "4.65")]

    def draw(sl):
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.20, 2.65, 1.10, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.26, 0.55, 0.42, letter, size=20, bold=True,
                    color=V.BLUE)
            textbox(sl, x, 2.20, 2.65, 1.10, value, size=32, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 3 * 2.85 + 1.325, 2.75, 2.80, 1.25,
                        color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.55, 5.55, "D - 4.65.", size=22,
                                  h=0.62))),
            capture(sl, lambda: (
                V.chart_shapes(V.pv_chart(
                    sl, 6.80, 3.50, ["O", ".", "t", "h", "th"], rows=2,
                    values=[["4", ".", "6", "5", ""],
                            ["4", ".", "0", "0", "6"]], col_w=0.80, size=22,
                    head_size=13, head_h=0.34, row_h=0.54))
                + [textbox(sl, 6.80, 4.94, 5.80, 0.40,
                           "Compare the tenths first: 6 beats 0.", size=17,
                           bold=True, color=CHALK)])),
        ]

    return hinge(
        prs, "Which of these is the largest?",
        "Compare the biggest place first. Show me A, B, C or D.",
        draw,
        "Choosing the one with the most digits",
        "Students who choose C are using a whole-number rule: more digits "
        "means bigger. To the right of the point it is the opposite - more "
        "digits means the pieces are smaller. Compare the tenths first, and "
        "only look further right when the tenths are equal.",
        [
            "SAY:",
            "- Four numbers, all starting with 4.",
            "- Which is the largest? Compare the biggest place first.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the tenths compared in a chart.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        V.chart_shapes(V.pv_chart(
            sl, 2.90, 2.25, ["O", ".", "t", "h", "th"], rows=4,
            values=[["4", ".", "0", "6", ""], ["4", ".", "6", "", ""],
                    ["4", ".", "0", "0", "6"], ["4", ".", "6", "5", ""]],
            col_w=0.95, size=24, head_size=14, head_h=0.40, row_h=0.58))
        textbox(sl, 7.60, 2.70, 5.00, 1.90,
                ["Line the numbers up under the point.",
                 "Compare the tenths column first.",
                 "Two of them have 0 tenths - they are the smallest.",
                 "Then compare the hundredths of the two that are left."],
                size=17, color=BLACK, space_after=6)
        textbox(sl, 0.95, 5.00, 11.60, 1.20,
                ["More digits after the point does not mean a bigger number.",
                 "4.006 has three decimal places but only 6 thousandths in it.",
                 "Always compare place by place, starting from the left."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Comparing Place by Place",
        "Line them up under the point, then compare from the left.",
        draw,
        [
            "SAY:",
            "- All four numbers, lined up under the decimal point.",
            "- Look only at the tenths column. What do you see?",
            "- Two have a zero there, so those two are the smallest.",
            "- Now the other two. Compare their hundredths.",
            "",
            "DO:",
            "- Cover everything except the tenths column with a strip of card.",
            "- Do the same for 0.8, 0.75 and 0.708.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.05, 11.45, 0.90,
                "A school orders 2 500 pencils. They arrive in boxes of 100. "
                "How many boxes is that? The delivery note says 2 500 pencils "
                "cost $625.00. What is the 2 in $625.00 worth?", size=20,
                color=BLACK)
        steps = [
            capture(sl, lambda: V.rename_row(
                sl, 1.10, 3.20, ["2 500 = 25 hundreds"], size=21, box_w=5.10,
                box_h=0.70)),
            capture(sl, lambda: V.rename_row(
                sl, 1.10, 4.05, ["So it is 25 boxes of 100"], size=21,
                box_w=5.10, box_h=0.70)),
            capture(sl, lambda: (
                V.chart_shapes(V.pv_chart(
                    sl, 7.00, 3.20, ["H", "T", "O", ".", "t", "h"], rows=1,
                    values=[["6", "2", "5", ".", "0", "0"]], col_w=0.86,
                    size=24, head_size=14, head_h=0.40, row_h=0.62))
                + [V.chart_ring(sl, 7.00, 3.20,
                                ["H", "T", "O", ".", "t", "h"], 1,
                                col_w=0.86, head_h=0.40, row_h=0.62)])),
            capture(sl, lambda: V.answer_banner(
                sl, 7.00, 4.42, 5.20, "The 2 is worth 20 dollars.", size=21,
                h=0.66)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.50, 10.10,
                "Renaming answers the first question. Place value answers the "
                "second.", size=20, h=0.68)),
        ]
        return steps

    return built(
        prs, "We Do: Using Place Value to Solve a Problem", "turntalk", draw,
        [
            "SAY:",
            "- Read the problem with me.",
            "- First question. How many hundreds are in 2 500? Turn and talk.",
            "- 25 hundreds, so 25 boxes.",
            "- Second question. What is the 2 in 625 worth? Look at the column.",
            "",
            "DO:",
            "- Turn and talk before each reveal.",
            "- Ask which idea from the week each question needed.",
            "",
            "CLICK 1 - renaming 2 500 as hundreds.",
            "CLICK 2 - the number of boxes.",
            "CLICK 3 - $625.00 in a chart.",
            "CLICK 4 - what the 2 is worth.",
            "CLICK 5 - which idea answered which question.",
            "",
            "TEACHER NOTES:",
            "Two different ideas from the week in one problem. Naming which one",
            "is being used is the skill today, not the arithmetic.",
        ],
        prompt="Two questions, and they need two different ideas from the week.",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "24 hundreds"), ("B", "240 hundreds"),
               ("C", "2 hundreds"), ("D", "2 400 hundreds")]

    def draw(sl):
        textbox(sl, 0.95, 2.05, 11.45, 0.52,
                "How many hundreds are in 2 400?", size=28, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.70, 2.65, 0.98, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.76, 0.55, 0.40, letter, size=19, bold=True,
                    color=V.BLUE)
            textbox(sl, x + 0.10, 2.70, 2.45, 0.98, value, size=18, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 1.325, 3.19, 2.80, 1.12, color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.86, 5.55, "A - 24 hundreds.",
                                  size=22, h=0.62))),
            capture(sl, lambda: (
                V.group_shapes(V.block_group(sl, 6.90, 3.60, {"H": 24},
                                             cell=0.026, label=False,
                                             per_row={"H": 12}))
                + [textbox(sl, 6.90, 4.44, 5.70, 0.80,
                           ["2 thousands is 20 hundreds.",
                            "20 hundreds and 4 hundreds is 24 hundreds."],
                           size=17, bold=True, color=CHALK, space_after=4)])),
        ]

    return hinge(
        prs, "How many hundreds are in 2 400?",
        "This is not asking which digit is in the hundreds place.",
        draw,
        "Reading the hundreds digit instead of counting the hundreds",
        "Students who choose C have read the digit in the hundreds column and "
        "stopped - the same slip as Monday, one place further left. The 2 "
        "thousands have to be counted as 20 hundreds first. Trade two thousand "
        "cubes for hundred flats and count them.",
        [
            "SAY:",
            "- How many hundreds are in 2 400?",
            "- Careful. This is not asking which digit sits in the hundreds",
            "  place.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the 2 thousands counted as 20 hundreds.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        V.group_shapes(V.block_group(sl, 1.10, 2.30, {"Th": 2, "H": 4},
                                     cell=0.062))
        V.rename_row(sl, 1.10, 4.60, ["2 thousands and 4 hundreds"], size=18,
                     box_w=4.80, box_h=0.62)
        V.group_shapes(V.block_group(sl, 6.90, 2.30, {"H": 24}, cell=0.030,
                                     label=True, per_row={"H": 8}))
        V.rename_row(sl, 6.90, 4.60, ["24 hundreds"], size=18, box_w=4.80,
                     box_h=0.62)
        textbox(sl, 0.95, 5.42, 11.60, 1.10,
                ["Every thousand is ten hundreds. Trade both thousands and "
                 "count them all.",
                 "20 hundreds from the thousands, plus the 4 already there, "
                 "makes 24 hundreds.",
                 "It is the same move as counting the tens in 245."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Counting All the Hundreds",
        "The thousands are made of hundreds too.",
        draw,
        [
            "SAY:",
            "- On the left, 2 400 the usual way. Two thousands and four",
            "  hundreds.",
            "- Now watch. Every thousand cube trades for ten hundred flats.",
            "- Two thousands gives twenty flats. Add the four we already had.",
            "- Twenty-four hundreds.",
            "",
            "DO:",
            "- Trade two real thousand cubes for hundred flats and count them.",
            "- Ask how many hundreds are in 3 600.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    textbox(sl, px + 0.22, py + 0.04, 4.60, 0.62,
            "A shop sells 1 800 stickers in packs of 100. How many packs?",
            size=16, bold=True, color=CHALK)
    V.rename_row(sl, px + 0.30, py + 0.76, ["1 800 = 18 hundreds"], size=18,
                 box_w=4.40, box_h=0.60)
    textbox(sl, px + 0.22, py + 1.48, 4.60, 0.86,
            ["Step 1: what is being counted? Hundreds.",
             "Step 2: rename the number as hundreds.",
             "Step 3: 1 thousand is 10 hundreds, plus 8 more."],
            size=14, color=BLACK, space_after=5)
    textbox(sl, px + 0.22, py + 2.42, 4.60, 0.46, "18 packs", size=22,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 2.94, 4.60, 0.40,
            "Write the renaming, then answer the question.", size=14,
            color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(a) What is the 6 worth in 468?",
                         "(b) Rename 350 as tens.",
                         "(c) Is 428 odd or even? How do you know?"],
                        size=17, color=BLACK, space_after=5)]

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(d) A box holds 100 pencils. How many boxes for "
                         "3 700 pencils?",
                         "(e) Write 26 045 in words, then say what the 6 is "
                         "worth.",
                         "(f) Order 0.6, 0.35, 0.53 and 0.5 from smallest to "
                         "largest."],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Choose Your Idea",
        ["Read the question", "Choose the idea you need", "Show your working"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "One idea each",
             "draw": mild},
            {"tier": "warm", "label": "Part 2", "blurb": "Now choose the idea",
             "draw": warm},
        ],
        "Name the idea you used beside every answer.",
        [
            "SAY:",
            "- Today you choose which idea from the week to use.",
            "- Write the idea you used beside each answer: renaming, place",
            "  value, odd and even, or comparing.",
            "- Part 1 tells you which one. Part 2 does not.",
            "",
            "DO:",
            "- 14 minutes across both Your Turn slides - this is the main task.",
            "- Blocks, grids and charts all available on the tables.",
            "- Print the Enabling Scaffold for anyone who needs the models drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) 400. (b) 35 tens. (c) even - the ones digit is",
            "8.",
            "Part 2 answers: (d) 37 boxes. (e) twenty-six thousand and forty-",
            "five; the 6 is worth 6 thousand. (f) 0.35, 0.5, 0.53, 0.6.",
            "",
            "WATCH FOR:",
            "- (f) is the sorter. A student who puts 0.35 last is counting",
            "  digits instead of comparing tenths.",
        ],
    )


def _worked_2(sl, px, py):
    V.number_line(sl, px + 0.45, py + 1.20, 4.20, 0.4, 0.5, 0.05, decimals=2,
                  label_size=12, minor=5)
    V.line_pointer(sl, px + 0.45, 4.20, py + 1.20, 0.4, 0.5, 0.425, "0.425")
    textbox(sl, px + 0.22, py + 1.88, 4.60, 1.05,
            ["0.425 is between 0.42 and 0.43.",
             "It is halfway between them, because 5 thousandths is half of one "
             "hundredth.",
             "So 0.42 < 0.425 < 0.43."],
            size=14, color=BLACK, space_after=4)
    textbox(sl, px + 0.22, py + 2.98, 4.60, 0.46,
            "Say which two numbers it sits between.", size=17, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(g) Write a number between 4 000 and 5 000 that has a "
                         "zero in the tens place. Explain what the zero does.",
                         "(h) Make the largest and the smallest four-digit "
                         "number you can from 7, 0, 4 and 9.",
                         "(i) Ben says 0.7 is smaller than 0.68. Draw something "
                         "that shows Ben is wrong."],
                        size=17, color=BLACK, space_after=5)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(j) Order 1.5, 1.45, 1.405 and 1.54, then place them "
                         "on a number line from 1.4 to 1.6.",
                         "(k) A baby echidna is 1.78 kg and a platypus is 1.708 "
                         "kg. Which is heavier? Justify with place value.",
                         "(l) Write a decimal between 2.34 and 2.35. Explain "
                         "how you know it fits between them."],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Design and Justify",
        ["Make it", "Test it", "Explain how you know"],
        "New move - justify a position", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Open-ended design",
             "draw": warm},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: ordering and justifying past two places",
             "draw": spicy, "size": 16},
        ],
        "Every answer needs a because. Draw a chart or a line to prove it.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- These questions have more than one right answer.",
            "- Whatever you write, you have to say how you know.",
            "- The tip box shows how to justify a position on a number line.",
            "",
            "DO:",
            "- Ask three students to show their Part 3 answers at the end.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers vary. (g) any number like 4 205; the zero holds the",
            "tens place. (h) 9 740 and 4 079 - zero cannot lead. (i) a grid or",
            "number line showing 0.7 as 70 hundredths against 68.",
            "Extension: (j) 1.405 < 1.45 < 1.5 < 1.54. (k) the echidna - 78",
            "hundredths against 70 hundredths and 8 thousandths. (l) any of",
            "2.341 to 2.349.",
            "",
            "WATCH FOR:",
            "- Answers with a number but no reasoning. The justification is the",
            "  part being assessed today.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_5 = dict(
    session=5,
    lesson_label="Lesson 5",
    topic="Place Value: All Together",
    header_notes=[
        "SAY:",
        "- Last session of the week. No new ideas today.",
        "- Today you choose which of the week's ideas to use.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 2, Session 5 of 5. This is the review and application",
        "lesson. The explicit teaching revisits the two moves students wobbled",
        "on: renaming across places, and comparing decimals where the digit",
        "count misleads.",
        "Blocks, hundred grids and blank charts all out on the tables.",
    ],
    review_focus="Which Rounding Is Best?",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Rounding to estimate an answer.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Same topic as yesterday, different numbers. Push for which rounding",
        "was best and why, not just the estimate.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: One Chart, Both Directions",
    launch_materials="Blocks, hundred grids and blank place-value charts",
    launch_notes=[
        "SAY:",
        "- For the Launch you just need your voice.",
        "",
        "DO:",
        "- Put blocks, hundred grids and blank charts on every table before the",
        "  lesson - students choose their own tool today.",
    ],
    launch=launch,
    intention="We are learning to choose and use what we know about place value "
              "to solve problems.",
    criteria=["I can say what a digit is worth and rename a number.",
              "I can compare and order whole numbers and decimals.",
              "I can explain which idea I used and why."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "Nothing here is new. The first criterion is Monday, the second is",
        "Tuesday and Thursday, and the third is the reasoning that today's core",
        "activity is really assessing.",
    ],
    word_a="Number line",
    word_b="Order",
    mini_a=mini_number_line,
    mini_b=mini_order,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_number_line,
    vocab_b=vocab_order,
    explore_title="Choosing the Right Idea",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, your grid book and",
        "  whichever tool helps you.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the models already drawn.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show how you know.",
    exit_questions=("How many hundreds are in 3 600?",
                    "Which is larger, 0.8 or 0.75? Explain using place value."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task of the week, on your whiteboard.",
        "- Both questions need a reason, not just a number.",
        "",
        "DO:",
        "- 4 minutes, silent and independent.",
        "",
        "TEACHER NOTES:",
        "Answers: 36 hundreds. 0.8 is larger - it is 80 hundredths and 0.75 is",
        "only 75 hundredths.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to record. A student who says 0.75 is larger",
        "  is still counting digits and needs the grid again next term.",
    ],
    reflect_criteria=["I can say what a digit is worth and rename a number.",
                      "I can compare and order whole numbers and decimals.",
                      "I can explain which idea I used and why."],
    reflect_question="Turn and talk: which idea from this week was the "
                     "trickiest?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner which idea was trickiest, and why.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take three partner answers before you finish the week.",
        "",
        "TEACHER NOTES:",
        "Comparing decimals and renaming across a zero are the two that",
        "usually come up. Note who is still unsure - they will need these again",
        "when decimals return.",
    ],
)
