"""
Session 2 - Numbers Beyond 10 000 (Year 3/4, Term 4 Week 2).

Core descriptors: VC2M3N02 - recognise, represent and order natural numbers
using the naming and writing conventions for numerals beyond 10 000; and
VC2M3N06 - estimate the quantity of objects in a collection, and choose which
place value to estimate to.

Those two belong in the same lesson: deciding to estimate a crowd to the nearest
thousand rather than the nearest ten is a place-value decision, not a separate
skill.

Floor: VC2M2N01 - order numbers and find missing numbers on a number line.
Ceiling: VC2M5N01 - ordering decimals past two places on a number line.
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, add_shape, capture, textbox,
)
import _pv_vis as V
import _ang_vis as ANG
from _pv_common import (
    built, hinge, reteach, review_slide, vocab_card, you_do_slide,
)

THTO = ["Th", "H", "T", "O"]
BIG = ["TTh", "Th", "H", "T", "O"]


# ======================================================================================
# Daily Review - turns compared to a right angle
# ======================================================================================

def _dial(fraction):
    def draw(sl, x, y, w, h):
        ANG.turn_dial(sl, x + w / 2.0, y + h * 0.44, min(h * 0.40, 1.00),
                      fraction, start_label=False)
    return draw


def _angle(base, size, square=False):
    def draw(sl, x, y, w, h):
        r, cx, cy = ANG.fit_figure(x + 0.30, y + 0.10, w - 0.60, h - 0.30,
                                   base, size)
        ANG.angle_figure(sl, cx, cy, r, base, size, square=square)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Turns and Right Angles",
        "A quarter turn is the same as one right angle. Compare each one to a "
        "right angle before you answer.",
        [
            {"q": "How many right angles?", "a": "1 - a quarter turn",
             "draw": _dial(0.25)},
            {"q": "How many right angles?", "a": "2 - a half turn",
             "draw": _dial(0.5)},
            {"q": "How many right angles?", "a": "3 - a three-quarter turn",
             "draw": _dial(0.75)},
            {"q": "Bigger or smaller than a right angle?",
             "a": "bigger - it is obtuse", "draw": _angle(10, 128)},
        ],
        [
            "SAY:",
            "- Daily Review. Turns and right angles, from last week.",
            "- A quarter turn is one right angle. A half turn is two.",
            "- Write how many right angles each turn is worth.",
            "",
            "DO:",
            "- Take a choral answer before each reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Number 4 is not a turn dial - it is a single angle to compare.",
            "",
            "WATCH FOR:",
            "- Students counting the red band instead of the finish line.",
        ],
        question_size=16,
        answer_size=19,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, four digits, with renaming
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Four Digits with Renaming"

FLUENCY_MODEL = dict(
    title="I Do: 5372 - 2648",
    icon_name="teacher",
    headers=THTO,
    top=["5", "3", "7", "2"],
    bottom=["2", "6", "4", "8"],
    steps=[
        {"ring": 3, "above": {2: "6", 3: "12"}, "strike": [2, 3],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "Ones: 2 take away 8 is not enough. Rename 1 ten, so we have "
                 "6 tens and 12 ones."},
        {"ans": (3, "4"), "text": "12 ones take away 8 ones leaves 4 ones."},
        {"ring": 2, "ans": (2, "2"),
         "text": "Tens: 6 tens take away 4 tens leaves 2 tens."},
        {"ring": 1, "above": {0: "4", 1: "13"}, "strike": [0, 1],
         "ans": (1, "7"),
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "Hundreds: 3 take away 6. Rename again, so 13 - 6 = 7."},
        {"ring": 0, "ans": (0, "2"),
         "text": "Thousands: 4 take away 2 leaves 2 thousands."},
    ],
    answer="5372 - 2648 = 2724",
    check="Check: 2724 + 2648 = 5372.",
    note_lines=[
        "SAY:",
        "- Same routine as yesterday. Two renames again.",
        "- Ones first. 2 take away 8. Not enough, so rename 1 ten.",
        "- Then check the hundreds before you subtract them.",
        "",
        "DO:",
        "- Cross out and rewrite each digit as you say the rename.",
        "",
        "CLICK 1 - the rename in the ones column.",
        "CLICK 2 - the ones answer.",
        "CLICK 3 - the tens column.",
        "CLICK 4 - the rename in the hundreds column, and its answer.",
        "CLICK 5 - the thousands column.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "The habit to build is checking every column before subtracting it, not",
        "discovering halfway through that it was too small.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 8463 - 5729",
    icon_name="whiteboard",
    headers=THTO,
    top=["8", "4", "6", "3"],
    bottom=["5", "7", "2", "9"],
    steps=[
        {"ring": 3, "above": {2: "5", 3: "13"}, "strike": [2, 3],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "Ones: 3 take away 9 is not enough. Rename 1 ten, so we have "
                 "5 tens and 13 ones."},
        {"ans": (3, "4"), "text": "13 ones take away 9 ones leaves 4 ones."},
        {"ring": 2, "ans": (2, "3"),
         "text": "Tens: 5 tens take away 2 tens leaves 3 tens."},
        {"ring": 1, "above": {0: "7", 1: "14"}, "strike": [0, 1],
         "ans": (1, "7"),
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "Hundreds: 4 take away 7. Rename again, so 14 - 7 = 7."},
        {"ring": 0, "ans": (0, "2"),
         "text": "Thousands: 7 take away 5 leaves 2 thousands."},
    ],
    answer="8463 - 5729 = 2734",
    check="Check: 2734 + 5729 = 8463.",
    note_lines=[
        "SAY:",
        "- Your turn. Four columns on your whiteboard.",
        "- Check every column before you subtract it.",
        "- Two renames again. Show your crossing out both times.",
        "",
        "DO:",
        "- 2 minutes. Look for the crossed-out digits on every board.",
        "",
        "CLICK 1 - the rename in the ones column.",
        "CLICK 2 - the ones answer.",
        "CLICK 3 - the tens column.",
        "CLICK 4 - the rename in the hundreds column, and its answer.",
        "CLICK 5 - the thousands column.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards showing 3326. Both renames were ignored and the smaller digit",
        "  was taken from the bigger one in every column.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Renaming Twice",
    worked=dict(
        headers=THTO,
        top=["7", "2", "5", "4"],
        bottom=["3", "8", "2", "6"],
        answer=["3", "4", "2", "8"],
        above={0: "6", 1: "12", 2: "4", 3: "14"},
        strikes=(0, 1, 2, 3),
        caption="7254 - 3826 = 3428",
        hints=[
            "Check each column before you subtract it.",
            "If the top digit is too small, rename from the left.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("84 - 47", "37"),
        ("623 - 285", "338"),
        ("3541 - 1827", "1714"),
        ("5236 - 2749", "2487"),
        ("9142 - 4568", "4574"),
        ("6413 - 2857", "3556"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Number 1 is a two-digit warm-up. Everyone can start there.",
        "- From number 4 on, most of them rename more than once.",
        "",
        "DO:",
        "- 8 to 10 minutes. Walk the room looking for crossed-out digits.",
        "- Reveal the answers one at a time and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Numbers 5 and 6 both leave a zero in a column after the first rename.",
        "That is exactly tomorrow's fluency - note who struggles.",
    ],
    footer="Show your renaming, not just the answer.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.scatter(sl, 0.95, 2.25, 4.60, 2.60, 220,
                                          dot=0.10)),
            capture(sl, lambda: V.estimate_frame(
                sl, 1.15, 2.45, 1.10, 0.85, "about 20 in this box")),
            capture(sl, lambda: V.rename_row(
                sl, 6.60, 2.40, ["About 20 in one box.",
                                 "About 10 boxes would cover them all.",
                                 "So about 200 altogether."],
                size=20, box_w=6.10, box_h=0.72)),
            capture(sl, lambda: V.rule_banner(
                sl, 6.60, 4.90, 6.10,
                "An estimate is a sensible close answer, not a guess.",
                size=19, h=0.66)),
        ]

    return built(
        prs, "How Many Dots Are There?", "turntalk", draw,
        [
            "SAY:",
            "- Do not count them all. Have a look and turn and talk.",
            "- Here is a better way. I am going to draw a box round some of them.",
            "- Count just this box. About twenty.",
            "- Now, how many boxes would it take to cover the lot? About ten.",
            "- So about two hundred. That is an estimate, not a guess.",
            "",
            "DO:",
            "- Take two or three guesses before you click the box on.",
            "- Ask what made the estimate better than the first guesses.",
            "",
            "CLICK 1 - the dots.",
            "CLICK 2 - the sample box.",
            "CLICK 3 - the reasoning.",
            "CLICK 4 - what an estimate is.",
            "",
            "TEACHER NOTES:",
            "Today has two halves: reading and writing big numbers, and choosing",
            "how precise an estimate needs to be. The Launch opens the second.",
        ],
        prompt="Do not count them. How many dots do you think there are?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_numeral(sl, cx, top, cw, ch):
    parts = V.numeral(sl, cx - 1.45, top + 0.42, "425000",
                      headers=["H", "T", "O", "H", "T", "O"], size=30)


def mini_estimate(sl, cx, top, cw, ch):
    V.scatter(sl, cx - 1.35, top + 0.34, 2.70, 1.20, 60, dot=0.10)
    V.estimate_frame(sl, cx - 1.20, top + 0.46, 0.70, 0.50)
    textbox(sl, cx - 1.45, top + 1.66, 2.90, 0.36, "about 60", size=16,
            bold=True, color=V.BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Numeral. The digits we write a number with.",
    "- Estimate. A sensible close answer, worked out by comparing.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Point at the space in 425 000 and ask why it is there.",
    "",
    "TEACHER NOTES:",
    "The space in a big numeral is a convention, not decoration - it marks off",
    "each group of three so the number can be read.",
]


def vocab_numeral(prs):
    def example(sl, x, y, w, h):
        parts = V.numeral(sl, x + 0.55, y + 0.20, "425000",
                          headers=["H", "T", "O", "H", "T", "O"], size=34)
        V.word_card(sl, x + 0.20, y + 1.50, 4.90,
                    "four hundred and twenty-five thousand", size=15, h=0.60)

    def nonexample(sl, x, y, w, h):
        parts = V.numeral(sl, x + 0.60, y + 0.20, "425000", size=34)
        textbox(sl, x + 0.20, y + 1.52, 4.90, 0.66,
                "No space, so the groups of three are hard to find.", size=15,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Numeral",
        "A numeral is the digits we use to write a number. Past 10 000 we leave "
        "a space after every group of three digits from the right.",
        ["425 000 - the space marks off the thousands.",
         "Read the left group, say thousand, then read the rest."],
        ["425000 written with no space at all.",
         "It is the same number, but much harder to read."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A numeral is the digits we write a number with.",
            "- Look at the space. It comes after every group of three, counting",
            "  from the right.",
            "- Read the left group first, say thousand, then read the rest.",
            "- Now the non-example. Same digits, no space. Harder, isn't it?",
            "",
            "DO:",
            "- Write 425000 on the board and add the space in front of them.",
            "",
            "TEACHER NOTES:",
            "The place names repeat inside each group: ones, tens, hundreds, then",
            "ones of thousands, tens of thousands, hundreds of thousands.",
        ],
    )


def vocab_estimate(prs):
    def example(sl, x, y, w, h):
        V.scatter(sl, x + 0.35, y + 0.16, 4.60, 1.50, 180, dot=0.09)
        V.estimate_frame(sl, x + 0.55, y + 0.32, 0.95, 0.62,
                         "about 20 in here")
        textbox(sl, x + 0.20, y + 1.88, 4.90, 0.40,
                "20 in a box, about 9 boxes - so about 180.", size=15,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        V.scatter(sl, x + 0.35, y + 0.16, 4.60, 1.50, 180, dot=0.09)
        textbox(sl, x + 0.20, y + 1.88, 4.90, 0.40,
                "\"About a million.\" Nothing was compared or counted.",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Estimate",
        "To estimate is to work out a sensible close answer by comparing to "
        "something you have counted.",
        ["Count one small box, then work out how many boxes would fit.",
         "That gives a close answer without counting every dot."],
        ["A number picked out of the air is a guess, not an estimate.",
         "Nothing was counted, so there is no reason behind it."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- To estimate is to work out a close answer by comparing.",
            "- In the example we counted one box, then thought about how many",
            "  boxes there were.",
            "- The non-example is just a number. Nothing was counted.",
            "",
            "DO:",
            "- Ask two students to estimate the books on a shelf and say what",
            "  they counted first.",
            "",
            "TEACHER NOTES:",
            "Always ask what did you count first. That question is what turns a",
            "guess into an estimate.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.chart_shapes(V.pv_chart(
                sl, 1.05, 2.10, BIG, rows=1,
                values=[["4", "2", "5", "0", "0", "0"][:5]], col_w=1.02,
                size=30, head_size=15))),
            capture(sl, lambda: (
                V.numeral(sl, 6.90, 2.20, "425000",
                          headers=["H", "T", "O", "H", "T", "O"],
                          size=34)["digits"]
                + V.numeral(sl, 6.90, 2.20, "425000",
                            headers=["H", "T", "O", "H", "T", "O"],
                            size=34)["labels"])),
            capture(sl, lambda: V.rule_banner(
                sl, 6.90, 3.60, 5.60,
                "The place names repeat in each group of three.", size=18,
                h=0.62, colour=V.BLUE)),
            capture(sl, lambda: V.word_card(
                sl, 6.90, 4.40, 5.60,
                "four hundred and twenty-five thousand", size=17, h=0.70)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.05, 4.40, 5.20,
                "Read the left group, say thousand, then read the rest.",
                size=17, h=0.70)),
        ]

    return built(
        prs, "Reading Numbers Beyond 10 000", "teacher", draw,
        [
            "SAY:",
            "- Here is a chart that goes past ten thousand.",
            "- Now the same number written as a numeral, with a space.",
            "- Look at the place names. Ones, tens, hundreds. Then they repeat.",
            "- So we read the left group first, say thousand, then the rest.",
            "- Four hundred and twenty-five thousand.",
            "",
            "DO:",
            "- Cover the right group with your hand and read the left one.",
            "- Have the class read the whole number with you twice.",
            "",
            "CLICK 1 - the chart.",
            "CLICK 2 - the numeral with its place names.",
            "CLICK 3 - the repeating pattern.",
            "CLICK 4 - the number in words.",
            "CLICK 5 - how to read it.",
            "",
            "TEACHER NOTES:",
            "The space is a writing convention, not decoration. It marks off the",
            "groups of three so the number can be read at a glance.",
        ],
        prompt="Past ten thousand the place names start again. Watch.",
    )


def i_do_2(prs):
    rows = [("999", "1000", "a new thousand"),
            ("9 999", "10 000", "a new ten thousand"),
            ("99 999", "100 000", "a new hundred thousand")]

    def draw(sl):
        steps = []
        for index, (before, after, note) in enumerate(rows):
            y = 2.20 + index * 1.15

            def one(y=y, before=before, after=after, note=note):
                made = [textbox(sl, 1.10, y, 2.90, 0.72, before, size=32,
                                bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE)]
                made += V.rename_arrow(sl, 4.20, y + 0.20, 1.10,
                                       "add 1", direction="right", size=15)
                made.append(textbox(sl, 5.75, y, 3.10, 0.72, after, size=32,
                                    bold=True, color=GREEN,
                                    align=PP_ALIGN.CENTER,
                                    anchor=MSO_ANCHOR.MIDDLE))
                made.append(textbox(sl, 9.10, y, 3.50, 0.72, note, size=18,
                                    bold=True, color=V.BLUE,
                                    anchor=MSO_ANCHOR.MIDDLE))
                return made

            steps.append(capture(sl, one))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.90, 10.10,
            "Every column fills up at nine, then rolls over to the next place.",
            size=20, h=0.66)))
        return steps

    return built(
        prs, "One More Than 999, 9999 and 99 999", "teacher", draw,
        [
            "SAY:",
            "- What is one more than 999? Say it with me.",
            "- Every column was full, so they all rolled over into a new place.",
            "- One more than 9999. And one more than 99 999.",
            "- Same pattern every time. Nine is as full as a column gets.",
            "",
            "DO:",
            "- Choral answer before each reveal.",
            "- Write 999 in a chart on the board and add one, column by column.",
            "",
            "CLICK 1 - one more than 999.",
            "CLICK 2 - one more than 9999.",
            "CLICK 3 - one more than 99 999.",
            "CLICK 4 - the pattern.",
            "",
            "TEACHER NOTES:",
            "This is the same rolling over that happens in the fluency renaming,",
            "just going the other way. Say that connection out loud.",
        ],
        prompt="What happens when a column is already full?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "4 006"), ("B", "40 006"), ("C", "40 600"),
               ("D", "400 006")]

    def draw(sl):
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.20, 2.65, 1.10, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.26, 0.55, 0.42, letter, size=20, bold=True,
                    color=V.BLUE)
            textbox(sl, x, 2.20, 2.65, 1.10, value, size=28, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2.85 + 1.325, 2.75, 2.80, 1.25, color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.55, 5.55, "B - 40 006.", size=22,
                                  h=0.62))),
            capture(sl, lambda: (
                V.chart_shapes(V.pv_chart(
                    sl, 6.70, 3.50, BIG, rows=1,
                    values=[["4", "0", "0", "0", "6"]], col_w=0.98, size=24,
                    head_size=13, head_h=0.38, row_h=0.60))
                + [textbox(sl, 6.70, 4.58, 6.00, 0.44,
                           "Forty thousand fills two places. The 6 is in the "
                           "ones.", size=17, bold=True, color=CHALK)])),
        ]

    return hinge(
        prs, "Which one is forty thousand and six?",
        "Say the number out loud first, then look at the columns.",
        draw,
        "Writing what you hear, left to right",
        "Students who choose A have written 4 for forty and 6 for six and "
        "stopped. Forty thousand needs the 4 in the tens of thousands place, "
        "which means every column to its right has to be filled - with zeros "
        "where there is nothing else to put.",
        [
            "SAY:",
            "- Say the number with me. Forty thousand and six.",
            "- Now look at the four numerals. Which one is it?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the number in a chart.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        V.chart_shapes(V.pv_chart(sl, 2.30, 2.30, BIG, rows=1,
                                  values=[["4", "0", "0", "0", "6"]],
                                  col_w=1.10, size=32, head_size=16))
        textbox(sl, 2.30, 3.86, 5.50, 0.44, "40 006", size=30, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, 8.30, 2.42, 4.30, 1.90,
                ["Say it in two pieces:",
                 "forty thousand ... and six.",
                 "Forty thousand needs the 4 in the tens of thousands column.",
                 "Everything to its right must be filled."],
                size=17, color=BLACK, space_after=6)
        textbox(sl, 0.95, 4.60, 11.60, 1.20,
                ["Write the biggest piece first, then fill every column to its "
                 "right.",
                 "A column with nothing in it gets a zero - it cannot be left "
                 "empty.",
                 "Count the columns before you write, not after."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Writing a Big Number",
        "Write the biggest piece first, then fill every column to its right.",
        draw,
        [
            "SAY:",
            "- Say the number in two pieces. Forty thousand, and six.",
            "- Forty thousand. Where does the 4 go? Tens of thousands.",
            "- Now every column to its right has to have something in it.",
            "- There are no hundreds, no tens - so those get zeros.",
            "",
            "DO:",
            "- Draw an empty chart and fill it in with the class, column by",
            "  column, saying what goes in each.",
            "- Do the same for sixty thousand and thirty.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        line = V.number_line(sl, 1.20, 3.35, 11.00, 10000, 60000, 10000,
                             labels=["10 000", "20 000", "30 000", "40 000",
                                     "50 000", "60 000"],
                             label_size=16)
        values = [("24 500", 24500), ("38 000", 38000), ("12 750", 12750),
                  ("51 200", 51200)]
        steps = []
        for index, (label, value) in enumerate(values):
            steps.append(capture(sl, lambda label=label, value=value:
                                 V.line_pointer(sl, 1.20, 11.00, 3.35, 10000,
                                                60000, value, label)))
        steps.append(capture(sl, lambda: V.compare_row(
            sl, 1.20, 4.70, 11.00,
            ["12 750", "24 500", "38 000", "51 200"], size=22, gap=0.60)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.70, 10.10,
            "Compare the biggest place first, then work right.", size=21,
            h=0.66)))
        return steps

    return built(
        prs, "We Do: Ordering Numbers Beyond 10 000", "turntalk", draw,
        [
            "SAY:",
            "- Four numbers to place on this line. It runs from 10 000 to",
            "  60 000.",
            "- 24 500. Turn and talk - between which two marks does it go?",
            "- 38 000. 12 750. 51 200.",
            "- Now let's put them in order, smallest to largest.",
            "",
            "DO:",
            "- Turn and talk before each placement.",
            "- Ask how they decided, not just where it went.",
            "",
            "CLICK 1 - 24 500.",
            "CLICK 2 - 38 000.",
            "CLICK 3 - 12 750.",
            "CLICK 4 - 51 200.",
            "CLICK 5 - the numbers in order.",
            "CLICK 6 - how to compare.",
            "",
            "TEACHER NOTES:",
            "12 750 is the one to watch. Some students will read it as bigger",
            "than 24 500 because it has more non-zero digits.",
        ],
        prompt="Where does each number belong on this line?",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "to the nearest ten"), ("B", "to the nearest hundred"),
               ("C", "to the nearest thousand"), ("D", "exactly")]

    def draw(sl):
        textbox(sl, 0.95, 2.05, 11.45, 0.50,
                "About how many people are at a football match?", size=22,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.68, 2.65, 1.00, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.74, 0.55, 0.40, letter, size=19, bold=True,
                    color=V.BLUE)
            textbox(sl, x + 0.10, 2.68, 2.45, 1.00, value, size=17, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2 * 2.85 + 1.325, 3.18, 2.80, 1.15,
                        color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.90, 5.55,
                                  "C - to the nearest thousand.", size=20,
                                  h=0.62))),
            capture(sl, lambda: V.rounding_line(
                sl, 7.00, 4.30, 5.20, 42000, 43000, 42380,
                note="42 380 people is about 42 000", label_size=15)),
        ]

    return hinge(
        prs, "Estimate a crowd to which place?",
        "Think about how precise the answer needs to be.",
        draw,
        "Estimating to a place that is far too precise",
        "Students who choose A are treating every estimate the same. Nobody "
        "counts a crowd to the nearest ten - the number changes while you "
        "count. The place you estimate to depends on how big the collection "
        "is and what the answer is for.",
        [
            "SAY:",
            "- A football crowd. About how many people?",
            "- Which place would you estimate to? Read the four choices.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Ask a student why the nearest ten would not work for a crowd.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - a real crowd number rounded to the nearest thousand.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        cases = [("Dots on a ladybird", "the nearest ten", 1.00),
                 ("Students in this school", "the nearest hundred", 5.30),
                 ("People at a football match", "the nearest thousand", 9.60)]
        for title, place, x in cases:
            V.object_card(sl, x, 2.35, 3.10, 0.90, title, fill=V.PALE_BLUE,
                          line=V.BLUE, size=16)
            textbox(sl, x, 3.36, 3.10, 0.50, "estimate to", size=15,
                    color=CHALK, align=PP_ALIGN.CENTER)
            V.object_card(sl, x, 3.80, 3.10, 0.80, place, fill=V.PALE_GREEN,
                          line=GREEN, size=17)
        textbox(sl, 0.95, 4.90, 11.60, 1.20,
                ["The bigger the collection, the bigger the place you estimate "
                 "to.",
                 "Estimating a crowd to the nearest ten is not more helpful - it "
                 "is just harder and no more true.",
                 "Ask: how precise does this answer actually need to be?"],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "How Precise Should It Be?",
        "The size of the collection decides how precise to be.",
        draw,
        [
            "SAY:",
            "- Dots on a ladybird. Small collection, so the nearest ten.",
            "- Students in this school. Bigger, so the nearest hundred.",
            "- A football crowd. Much bigger, so the nearest thousand.",
            "- The bigger the collection, the bigger the place we estimate to.",
            "",
            "DO:",
            "- Name three more collections and have the class choose the place.",
            "- Include a small one so they do not just always say thousand.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    V.chart_shapes(V.pv_chart(sl, px + 0.24, py + 0.06, BIG, rows=1,
                              values=[["6", "3", "0", "4", "0"]], col_w=0.88,
                              size=24, head_size=13, head_h=0.38, row_h=0.62))
    textbox(sl, px + 0.22, py + 1.18, 4.60, 0.86,
            ["Step 1: write the biggest piece - sixty-three thousand.",
             "Step 2: fill every column to its right.",
             "Step 3: put a zero anywhere there is nothing."],
            size=14, color=BLACK, space_after=5)
    textbox(sl, px + 0.22, py + 2.14, 4.60, 0.46, "63 040", size=24, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 2.64, 4.60, 0.72,
            "sixty-three thousand and forty", size=17, bold=True, color=V.TEAL,
            align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(a) Write 4 205 in words.",
                         "(b) Write \"two thousand, six hundred and nine\" as a "
                         "numeral.",
                         "(c) What is one more than 999? And one more than "
                         "9 999?"],
                        size=17, color=BLACK, space_after=5)]

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(d) Write these as numerals: fifty-two thousand and "
                         "eight; ninety thousand, four hundred.",
                         "(e) Write 71 306 and 40 950 in words.",
                         "(f) Order these smallest to largest: 24 500, 12 750, "
                         "38 000, 51 200."],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Big Numbers",
        ["Say it in pieces", "Write the biggest piece first",
         "Fill every column to its right"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Up to four digits",
             "draw": mild},
            {"tier": "warm", "label": "Part 2", "blurb": "Now past 10 000",
             "draw": warm},
        ],
        "Draw a chart for every number before you write it.",
        [
            "SAY:",
            "- Your turn, in your grid book.",
            "- Draw the chart first, every time. It stops the zeros going wrong.",
            "- Part 1 stays under ten thousand. Part 2 goes past it.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides.",
            "- Print the Enabling Scaffold for anyone who needs the chart drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) four thousand, two hundred and five.",
            "(b) 2 609. (c) 1000 and 10 000.",
            "Part 2 answers: (d) 52 008 and 90 400. (e) seventy-one thousand,",
            "three hundred and six; forty thousand, nine hundred and fifty.",
            "(f) 12 750, 24 500, 38 000, 51 200.",
            "",
            "WATCH FOR:",
            "- Missing zeros in (d). A student who writes 528 has heard the",
            "  words but not counted the columns.",
        ],
    )


def _worked_2(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.34,
            "Choosing which place to estimate to", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.scatter(sl, px + 0.40, py + 0.46, 4.30, 1.30, 160, dot=0.085)
    V.estimate_frame(sl, px + 0.60, py + 0.60, 0.85, 0.55)
    textbox(sl, px + 0.22, py + 1.94, 4.60, 0.86,
            ["Count one box: about 20.",
             "About 8 boxes would cover them all.",
             "20 times 8 is about 160."],
            size=14, color=BLACK, space_after=4)
    textbox(sl, px + 0.22, py + 2.88, 4.60, 0.46,
            "About 160 - estimated to the nearest ten", size=17, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(g) Which place would you estimate each of these to? "
                         "Seats in a car; students at assembly; people at a "
                         "concert.",
                         "(h) A jar holds about 30 lollies. About how many are "
                         "in 9 jars? Say which place you estimated to.",
                         "(i) Is 5 000 a sensible estimate for the students in "
                         "this school? Explain."],
                        size=17, color=BLACK, space_after=5)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(j) Order these from smallest to largest: 3.7, 3.07, "
                         "3.702, 3.72.",
                         "(k) Draw a number line from 3.7 to 3.8 and place "
                         "3.75, 3.702 and 3.78 on it. Justify each one.",
                         "(l) Two long jumps measure 3.72 m and 3.702 m. "
                         "Which is longer, and how do you know?"],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Estimating Sensibly",
        ["Count a sample", "Work out how many samples",
         "Say which place you estimated to"],
        "New move - choosing the place", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Estimating in context",
             "draw": warm},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: ordering decimals on a number line",
             "draw": spicy, "size": 16},
        ],
        "Every estimate needs the place you estimated to written beside it.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- Part 3 is about choosing how precise to be.",
            "- Every answer needs the place you estimated to written next to it.",
            "- The Extension takes place value the other way, into decimals.",
            "",
            "DO:",
            "- Ask three students to read their answer to (i) out loud.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (g) nearest one, nearest hundred, nearest thousand.",
            "(h) about 270, to the nearest ten. (i) no - accept any reasoning",
            "that compares 5 000 to the actual size of the school.",
            "Extension: (j) 3.07 < 3.7 < 3.702 < 3.72. (k) 3.702 sits just past",
            "3.7; 3.75 is halfway; 3.78 is near 3.8. (l) the 3.72 m jump - 3.72",
            "is 72 hundredths, 3.702 is 70 hundredths and 2 thousandths.",
            "",
            "WATCH FOR:",
            "- In (j), students who order by how many digits there are will put",
            "  3.702 last. Send them to the number line in (k).",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Place Value: Numbers Beyond 10 000",
    header_notes=[
        "SAY:",
        "- Yesterday we learned what each place is worth.",
        "- Today we take the same chart further left, past ten thousand.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 2, Session 2 of 5. Two things share this lesson: reading",
        "and writing numerals past 10 000, and choosing which place to estimate",
        "to. They belong together - deciding to estimate a crowd to the nearest",
        "thousand is a place-value decision.",
        "Keep the place-value chart from Session 1 on display.",
    ],
    review_focus="Turns Compared to a Right Angle",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Turns and right angles, from last week.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Week 1 angles unit. Keep it brisk.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: How Many Dots?",
    launch_materials="A jar of counters or pegs for a real estimate",
    launch_notes=[
        "SAY:",
        "- For the Launch you just need your eyes and your partner.",
        "",
        "DO:",
        "- Fill a clear jar with counters before the lesson if you can - a real",
        "  collection beats a picture.",
    ],
    launch=launch,
    intention="We are learning to read, write and order numbers beyond 10 000, "
              "and to estimate sensibly.",
    criteria=["I can read and write numbers up to four digits.",
              "I can read, write and order numbers beyond 10 000.",
              "I can estimate a collection and say which place I estimated to."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is yesterday's work, so everyone can reach it. The",
        "second is today's new move. The third is the estimating half, and it is",
        "what the second hinge question checks.",
    ],
    word_a="Numeral",
    word_b="Estimate",
    mini_a=mini_numeral,
    mini_b=mini_estimate,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_numeral,
    vocab_b=vocab_estimate,
    explore_title="Reading, Writing and Ordering Big Numbers",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the chart already drawn.",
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
    exit_questions=("Write \"thirty thousand and five\" as a numeral.",
                    "Would you estimate the students in this school to the "
                    "nearest ten, hundred or thousand? Why?"),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=17,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. The second one needs a reason.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "",
        "TEACHER NOTES:",
        "Answers: 30 005. The nearest hundred is the usual answer for a school;",
        "accept the nearest ten with a good reason for a very small school.",
        "",
        "WATCH FOR:",
        "- Students writing 305 or 3005 for question 1. They have heard the",
        "  words but not counted the columns.",
    ],
    reflect_criteria=["I can read and write numbers up to four digits.",
                      "I can read, write and order numbers beyond 10 000.",
                      "I can estimate and say which place I estimated to."],
    reflect_question="Turn and talk: why does a big numeral have a space in it?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why a big numeral has a space in it.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: it marks off each group of three so we can read it.",
        "Tomorrow we look at what the ones digit alone can tell us.",
    ],
)
