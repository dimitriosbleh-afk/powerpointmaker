"""
Session 1 - Renaming Numbers and the Job of Zero (Year 3/4, Term 4 Week 2).

Core descriptor: VC2M3N02 - recognise and represent natural numbers using the
naming and writing conventions, which starts with knowing what each place is
worth.

Floor: VC2M2N02 - partition, rearrange, regroup and rename two- and three-digit
numbers, and recognise the role of a zero digit. That descriptor is doing most
of the work today, which is why the Mild set sits so comfortably on it.

Ceiling: VC2M5N01 - the same renaming move applied right of the decimal point.

The session turns on one sentence: renaming changes how a number is grouped, not
how much it is. Both hinge questions check exactly that, one for renaming and
one for the zero digit.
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

HTO = ["H", "T", "O"]
THTO = ["Th", "H", "T", "O"]


# ======================================================================================
# Daily Review - angles are a measure of turn (last week's unit, spaced)
# ======================================================================================

def _dial(fraction):
    def draw(sl, x, y, w, h):
        ANG.turn_dial(sl, x + w / 2.0, y + h * 0.44, min(h * 0.40, 1.05),
                      fraction, start_label=False)
    return draw


def _angle(base, size):
    def draw(sl, x, y, w, h):
        r, cx, cy = ANG.fit_figure(x + 0.30, y + 0.10, w - 0.60, h - 0.30,
                                   base, size)
        ANG.angle_figure(sl, cx, cy, r, base, size)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: An Angle is a Measure of Turn",
        "Grey is where the pointer started. Red is where it finished. Write the "
        "name of the turn.",
        [
            {"q": "Name the turn", "a": "a quarter turn", "draw": _dial(0.25)},
            {"q": "Name the turn", "a": "a half turn", "draw": _dial(0.5)},
            {"q": "Name the turn", "a": "a full turn", "draw": _dial(1.0)},
            {"q": "Bigger or smaller than a quarter turn?",
             "a": "smaller - it is an acute angle", "draw": _angle(12, 42)},
        ],
        [
            "SAY:",
            "- Daily Review. Back to angles from last week.",
            "- An angle is an amount of turn. Grey is the start, red is the",
            "  finish.",
            "- Write the name of each turn on your whiteboard.",
            "- Number 4 is not a dial. Compare it to a quarter turn.",
            "",
            "DO:",
            "- Give about 20 seconds per question, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "A quarter turn and a right angle are the same amount of turn. Say",
            "that out loud on number 4.",
            "",
            "WATCH FOR:",
            "- Students naming the turn from how much red they can see rather",
            "  than where the pointer finished.",
        ],
        question_size=17,
        answer_size=19,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, four digits, with renaming
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Four Digits with Renaming"

FLUENCY_MODEL = dict(
    title="I Do: 7462 - 3548",
    icon_name="teacher",
    headers=THTO,
    top=["7", "4", "6", "2"],
    bottom=["3", "5", "4", "8"],
    steps=[
        {"ring": 3, "above": {2: "5", 3: "12"}, "strike": [2, 3],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "Ones: 2 take away 8 is not enough. Rename 1 ten, so we have "
                 "5 tens and 12 ones."},
        {"ans": (3, "4"), "text": "12 ones take away 8 ones leaves 4 ones."},
        {"ring": 2, "ans": (2, "1"),
         "text": "Tens: 5 tens take away 4 tens leaves 1 ten."},
        {"ring": 1, "above": {0: "6", 1: "14"}, "strike": [0, 1],
         "ans": (1, "9"),
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "Hundreds: 4 take away 5. Rename again, so 14 - 5 = 9."},
        {"ring": 0, "ans": (0, "3"),
         "text": "Thousands: 6 take away 3 leaves 3 thousands."},
    ],
    answer="7462 - 3548 = 3914",
    check="Check: 3914 + 3548 = 7462.",
    note_lines=[
        "SAY:",
        "- Four columns, and this one renames twice.",
        "- Ones first. 2 take away 8. Not enough, so rename 1 ten.",
        "- 6 tens becomes 5 tens. 2 ones becomes 12 ones.",
        "- Keep going left. When the hundreds are too small, rename again.",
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
        "Say rename, not borrow. Nothing is being lent - a ten is being changed",
        "into ten ones, and the total has not changed at all.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 8352 - 4617",
    icon_name="whiteboard",
    headers=THTO,
    top=["8", "3", "5", "2"],
    bottom=["4", "6", "1", "7"],
    steps=[
        {"ring": 3, "above": {2: "4", 3: "12"}, "strike": [2, 3],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "Ones: 2 take away 7 is not enough. Rename 1 ten, so we have "
                 "4 tens and 12 ones."},
        {"ans": (3, "5"), "text": "12 ones take away 7 ones leaves 5 ones."},
        {"ring": 2, "ans": (2, "3"),
         "text": "Tens: 4 tens take away 1 ten leaves 3 tens."},
        {"ring": 1, "above": {0: "7", 1: "13"}, "strike": [0, 1],
         "ans": (1, "7"),
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "Hundreds: 3 take away 6. Rename again, so 13 - 6 = 7."},
        {"ring": 0, "ans": (0, "3"),
         "text": "Thousands: 7 take away 4 leaves 3 thousands."},
    ],
    answer="8352 - 4617 = 3735",
    check="Check: 3735 + 4617 = 8352.",
    note_lines=[
        "SAY:",
        "- Your turn. Four columns on your whiteboard.",
        "- Check the ones first. Then check the hundreds.",
        "- This one needs two renames. Show your crossing out both times.",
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
        "- Boards showing 4345. That is the smaller digit taken from the bigger",
        "  one in each column, with both renames ignored.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Renaming Twice",
    worked=dict(
        headers=THTO,
        top=["6", "4", "7", "1"],
        bottom=["2", "5", "3", "8"],
        answer=["3", "9", "3", "3"],
        above={0: "5", 1: "14", 2: "6", 3: "11"},
        strikes=(0, 1, 2, 3),
        caption="6471 - 2538 = 3933",
        hints=[
            "Ones first. If the top digit is too small, rename.",
            "Check every column before you subtract it.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("72 - 38", "34"),
        ("543 - 276", "267"),
        ("4172 - 1548", "2624"),
        ("6315 - 2748", "3567"),
        ("8203 - 4657", "3546"),
        ("7124 - 3856", "3268"),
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
        "Number 5 has a zero in the tens column, so the rename has to come from",
        "two columns over. That is the whole of Wednesday's fluency - if several",
        "students stall here, model it now.",
    ],
    footer="Show your renaming, not just the answer.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.group_shapes(V.block_group(
                    sl, 0.95, 2.20, {"H": 2, "T": 4, "O": 5}))),
            capture(sl, lambda: V.rename_row(
                sl, 7.20, 2.45, ["2 hundreds, 4 tens and 5 ones"],
                box_w=5.30)),
            capture(sl, lambda: V.rename_row(
                sl, 7.20, 3.35, ["1 hundred, 14 tens and 5 ones"],
                box_w=5.30)),
            capture(sl, lambda: V.rename_row(
                sl, 7.20, 4.25, ["24 tens and 5 ones"], box_w=5.30)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.60, 10.10,
                "Same number every time. Only the grouping changed.", size=22,
                h=0.70)),
        ]

    return built(
        prs, "How Many Ways Can You Make 245?", "materials", draw,
        [
            "SAY:",
            "- Here is 245 made with blocks. Two hundreds, four tens, five ones.",
            "- Now watch. I am going to break one hundred into ten tens.",
            "- Same blocks, same amount - but now I say it a different way.",
            "- And if I break the other hundred too, I have 24 tens and 5 ones.",
            "",
            "DO:",
            "- Do this with real MAB on the visualiser as each line appears.",
            "- Ask: did the amount change? Did the way we say it change?",
            "",
            "CLICK 1 - the blocks.",
            "CLICK 2 - the standard grouping.",
            "CLICK 3 - one hundred broken into tens.",
            "CLICK 4 - both hundreds broken into tens.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember renaming from earlier years; if it feels",
            "new, that is okay - we build it together.",
        ],
        prompt="Watch the blocks. The number stays the same every time.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_place_value(sl, cx, top, cw, ch):
    V.pv_chart(sl, cx - 1.65, top + 0.40, HTO, rows=1,
               values=[["3", "6", "2"]], col_w=1.10, size=30, head_size=17)


def mini_rename(sl, cx, top, cw, ch):
    V.pv_chart(sl, cx - 1.45, top + 0.24, ["H", "T"], rows=1,
               values=[["2", "4"]], col_w=1.10, size=28, head_size=16)
    V.rename_arrow(sl, cx - 0.35, top + 1.42, 0.80, "1 hundred = 10 tens",
                   size=13)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Place value. Where a digit sits tells you what it is worth.",
    "- Rename. Grouping the same amount a different way.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Point at the 6 in the first chart and ask what it is worth.",
    "",
    "TEACHER NOTES:",
    "Rename is the word we use all week - in the fluency as well as the lesson.",
]


def vocab_place_value(prs):
    def example(sl, x, y, w, h):
        V.pv_chart(sl, x + 0.75, y + 0.10, HTO, rows=1,
                   values=[["3", "6", "2"]], col_w=1.05, size=30, head_size=17)
        V.expander(sl, x + 0.35, y + 1.66, ["300", "60", "2"], size=22,
                   box_w=1.15, box_h=0.62, gap=0.32,
                   colours=[V.PLACE_COLOUR["H"], V.PLACE_COLOUR["T"],
                            V.PLACE_COLOUR["O"]])

    def nonexample(sl, x, y, w, h):
        for i, (digit, value) in enumerate((("3", "3"), ("3", "30"),
                                            ("3", "300"))):
            bx = x + 0.45 + i * 1.65
            V.object_card(sl, bx, y + 0.30, 1.40, 0.86, digit, sub=None,
                          fill=V.PALE_RED, line=RED, size=30)
            textbox(sl, bx - 0.10, y + 1.26, 1.60, 0.36, "worth 3?", size=15,
                    bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.30, y + 1.86, 4.70, 0.70,
                "A digit is not always worth the same. Where it sits decides.",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Place value",
        "Place value means the value a digit has because of where it sits in "
        "the number.",
        ["The 3 sits in the hundreds place, so it is worth 300.",
         "The 6 is worth 60 and the 2 is worth 2."],
        ["The digit 3 is not always worth 3.",
         "In 300 it is worth three hundred, not three."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Place value means what a digit is worth because of where it sits.",
            "- Point at the 3. It is in the hundreds place, so it is worth 300.",
            "- Now the non-example. Is the digit 3 always worth 3?",
            "- No. Where it sits decides what it is worth.",
            "",
            "DO:",
            "- Write 3, 30 and 300 on the board and ask what the 3 is worth.",
            "",
            "TEACHER NOTES:",
            "The expander underneath is the check: 300 + 60 + 2 must rebuild the",
            "number. Come back to it whenever a student is unsure.",
        ],
    )


def vocab_rename(prs):
    def example(sl, x, y, w, h):
        parts = V.block_group(sl, x + 0.30, y + 0.10, {"H": 1, "T": 4, "O": 5},
                              cell=0.085, label=False)
        V.rename_row(sl, x + 0.35, y + 1.90, ["1 hundred, 14 tens and 5 ones"],
                     size=17, box_w=4.60, box_h=0.58)

    def nonexample(sl, x, y, w, h):
        V.pv_chart(sl, x + 0.20, y + 0.24, HTO, rows=1,
                   values=[["2", "4", "5"]], col_w=0.72, size=22, head_size=14,
                   head_h=0.42, row_h=0.68)
        textbox(sl, x + 2.46, y + 0.50, 0.56, 0.62, "->", size=24, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        V.pv_chart(sl, x + 3.06, y + 0.24, HTO, rows=1,
                   values=[["2", "5", "4"]], col_w=0.72, size=22, head_size=14,
                   head_h=0.42, row_h=0.68, row_colors=[RED])
        textbox(sl, x + 0.30, y + 1.86, 4.70, 0.70,
                "Swapping digits makes a different number, not the same one.",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Rename",
        "To rename a number is to group the same amount a different way. The "
        "amount does not change.",
        ["245 blocks, with one hundred broken into ten tens.",
         "Still 245 - now said as 1 hundred, 14 tens and 5 ones."],
        ["245 changed into 254 is not renaming.",
         "That is a different number, because the digits moved place."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- To rename is to group the same amount a different way.",
            "- Look at the blocks. One hundred has been broken into ten tens.",
            "- How many blocks are there altogether? Still 245.",
            "- Now the non-example. 245 and 254 - is that renaming?",
            "",
            "DO:",
            "- Break a hundred flat into ten rods on the visualiser and count.",
            "",
            "TEACHER NOTES:",
            "The test for renaming is always the same question: is it still the",
            "same amount? If the amount changed, it was not a rename.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.pv_chart(
                sl, 1.20, 2.10, THTO, rows=1, values=[["1", "5", "7", "4"]],
                col_w=1.05)["heads"]),
            capture(sl, lambda: V.pv_chart(
                sl, 1.20, 2.10, THTO, rows=1, values=[["1", "5", "7", "4"]],
                col_w=1.05)["cells"][0]),
            capture(sl, lambda: V.group_shapes(V.block_group(
                    sl, 1.20, 3.90, {"Th": 1, "H": 5, "T": 7, "O": 4},
                    cell=0.085))),
            capture(sl, lambda: V.expander(
                sl, 6.60, 2.28, ["1000", "500", "70", "4"], size=22,
                box_w=1.30, box_h=0.70, gap=0.30,
                colours=[V.PLACE_COLOUR["Th"], V.PLACE_COLOUR["H"],
                         V.PLACE_COLOUR["T"], V.PLACE_COLOUR["O"]])),
            capture(sl, lambda: V.rule_banner(
                sl, 6.60, 3.30, 6.00,
                "Where a digit sits decides what it is worth.", size=20,
                h=0.66)),
        ]

    return built(
        prs, "Every Digit Has a Job", "teacher", draw,
        [
            "SAY:",
            "- Here is a place-value chart. Thousands, hundreds, tens, ones.",
            "- Now the number: one, five, seven, four.",
            "- Watch the blocks. One thousand cube, five hundred flats, seven",
            "  ten rods and four ones.",
            "- Written out, that is 1000 plus 500 plus 70 plus 4.",
            "",
            "DO:",
            "- Build 1574 with real MAB as the blocks appear.",
            "- Point at each digit and ask what it is worth before you click.",
            "",
            "CLICK 1 - the chart headings.",
            "CLICK 2 - the digits.",
            "CLICK 3 - the blocks.",
            "CLICK 4 - the number written out in parts.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "The colours match across the chart, the blocks and the parts, so a",
            "student can track one place through all three. Say the colour out",
            "loud the first time.",
        ],
        prompt="One number, shown three ways. Watch what each digit is worth.",
    )


def i_do_2(prs):
    def draw(sl):
        V.pv_chart(sl, 1.20, 2.05, THTO, rows=1, values=[["1", "5", "7", "4"]],
                   col_w=1.05)
        return [
            capture(sl, lambda: V.chart_ring(sl, 1.20, 2.05, THTO, 0)),
            capture(sl, lambda: V.rename_arrow(
                sl, 1.55, 3.60, 1.20, "1 thousand = 10 hundreds", size=16)),
            capture(sl, lambda: V.chart_fill(
                sl, 1.20, 2.05, THTO, 0, 1, "15", col_w=1.05, size=28)),
            capture(sl, lambda: V.rename_row(
                sl, 6.60, 2.20, ["1 thousand, 5 hundreds, 7 tens and 4 ones",
                                 "15 hundreds, 7 tens and 4 ones"],
                size=19, box_w=6.10, box_h=0.72)),
            capture(sl, lambda: V.answer_banner(
                sl, 6.60, 4.05, 6.10, "Both say 1574.", size=24, h=0.68)),
        ]

    return built(
        prs, "The Same Number, Renamed", "teacher", draw,
        [
            "SAY:",
            "- Same number as before. Watch the thousands column.",
            "- One thousand is the same as ten hundreds. I can trade it over.",
            "- Now the hundreds column holds 15 instead of 5.",
            "- Read both lines with me. They are the same number.",
            "",
            "DO:",
            "- Trade a real thousand cube for ten hundred flats on the bench.",
            "- Ask: are there more blocks now? Is there more number?",
            "",
            "CLICK 1 - the thousands column.",
            "CLICK 2 - the trade.",
            "CLICK 3 - the hundreds column, now holding 15.",
            "CLICK 4 - both ways of saying it.",
            "CLICK 5 - the check.",
            "",
            "TEACHER NOTES:",
            "There are more blocks after the trade but not more number. That",
            "distinction is the whole lesson - draw it out.",
        ],
        prompt="1574 again. This time we rename a thousand into hundreds.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "2"), ("B", "4"), ("C", "24"), ("D", "240")]

    def draw(sl):
        textbox(sl, 0.95, 2.10, 11.45, 0.62,
                "245  =  _____ tens and 5 ones", size=32, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.90, 2.65, 1.00, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.96, 0.55, 0.42, letter, size=20, bold=True,
                    color=V.BLUE)
            textbox(sl, x, 2.90, 2.65, 1.00, value, size=30, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2 * 2.85 + 1.325, 3.40, 2.80, 1.15,
                        color=GREEN)]
                + V.answer_banner(sl, 0.80, 4.10, 5.55, "C - 24 tens.",
                                  size=22, h=0.62))),
            capture(sl, lambda: (
                V.group_shapes(V.block_group(
                    sl, 6.70, 3.98, {"T": 20}, cell=0.070, label=False))
                + [textbox(sl, 6.70, 4.90, 6.00, 0.62,
                           "2 hundreds is 20 tens. 20 tens and 4 tens is 24 tens.",
                           size=17, bold=True, color=CHALK)])),
        ]

    return hinge(
        prs, "How many tens are in 245?",
        "Careful - this is not asking which digit is in the tens place.",
        draw,
        "Reading the tens digit instead of counting the tens",
        "Students who choose B have read the digit sitting in the tens column "
        "and stopped. The question asks how many tens are in the whole number, "
        "so the 2 hundreds have to be counted as 20 tens first. Break a hundred "
        "flat into rods and count them with the class.",
        [
            "SAY:",
            "- Read the sentence with me. 245 equals blank tens and 5 ones.",
            "- Careful. This is not asking which digit is in the tens place.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the 2 hundreds counted as 20 tens.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        parts = V.block_group(sl, 1.10, 2.30, {"H": 2, "T": 4, "O": 5},
                              cell=0.085)
        V.rename_row(sl, 1.10, 4.55, ["2 hundreds, 4 tens and 5 ones"],
                     size=18, box_w=4.60, box_h=0.60)
        for group in V.block_group(sl, 6.60, 2.30, {"T": 24, "O": 5},
                                   cell=0.052, label=True).values():
            pass
        V.rename_row(sl, 6.60, 4.55, ["24 tens and 5 ones"], size=18,
                     box_w=4.60, box_h=0.60)
        textbox(sl, 0.95, 5.40, 11.60, 1.10,
                ["Every hundred is ten tens. Break both hundreds and count "
                 "them all.",
                 "20 tens from the hundreds, plus the 4 tens already there, "
                 "makes 24 tens.",
                 "The 5 ones never moved."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Counting All the Tens",
        "The hundreds are made of tens too.",
        draw,
        [
            "SAY:",
            "- On the left, 245 the usual way. Two hundreds, four tens, five ones.",
            "- Now watch. Every hundred flat breaks into ten rods.",
            "- Two hundreds gives twenty rods. Add the four we already had.",
            "- Twenty-four tens, and the five ones are untouched.",
            "",
            "DO:",
            "- Break two real hundred flats into rods and count them out loud.",
            "- Do the same with 316 and ask how many tens.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.pv_chart(sl, 1.30, 2.05, HTO, rows=1, values=[["3", "6", "2"]],
                   col_w=1.15, size=34)
        rows = [
            "3 hundreds, 6 tens and 2 ones",
            "2 hundreds, 16 tens and 2 ones",
            "36 tens and 2 ones",
            "362 ones",
        ]
        steps = []
        for index, text in enumerate(rows):
            steps.append(capture(sl, lambda index=index, text=text:
                                 V.rename_row(sl, 5.70, 2.10 + index * 0.86,
                                              [text], size=20, box_w=6.90,
                                              box_h=0.72)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.80, 10.10,
            "Four ways to say it. Every one of them is 362.", size=21, h=0.66)))
        return steps

    return built(
        prs, "We Do: Four Ways to Say 362", "turntalk", draw,
        [
            "SAY:",
            "- 362. Let's say it four different ways.",
            "- The usual way first. Three hundreds, six tens, two ones.",
            "- Now trade one hundred for ten tens. What do we have?",
            "- Turn and talk. Trade the other hundred as well. How many tens?",
            "- And if we broke every ten into ones?",
            "",
            "DO:",
            "- Turn and talk before each reveal.",
            "- Trade real blocks on the visualiser as each line lands.",
            "",
            "CLICK 1 - the standard grouping.",
            "CLICK 2 - one hundred traded for ten tens.",
            "CLICK 3 - both hundreds traded.",
            "CLICK 4 - everything as ones.",
            "CLICK 5 - the check.",
            "",
            "TEACHER NOTES:",
            "Ask after every line: is it still 362? That question is the point of",
            "the whole session.",
        ],
        prompt="How many different ways can we group 362?",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "808"), ("B", "880"), ("C", "818"), ("D", "88")]

    def draw(sl):
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.20, 2.65, 1.10, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.26, 0.55, 0.42, letter, size=20, bold=True,
                    color=V.BLUE)
            textbox(sl, x, 2.20, 2.65, 1.10, value, size=34, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 1.325, 2.75, 2.80, 1.25, color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.55, 5.55, "A - 808.", size=22,
                                  h=0.62))),
            capture(sl, lambda: (
                V.chart_shapes(V.pv_chart(
                    sl, 6.70, 3.45, HTO, rows=2,
                    values=[["8", "0", "8"], ["8", "8", "0"]], col_w=0.85,
                    size=22, head_size=15, head_h=0.36, row_h=0.54))
                + [textbox(sl, 9.35, 3.84, 1.60, 0.40, "808", size=17,
                           bold=True, color=GREEN),
                   textbox(sl, 9.35, 4.38, 1.60, 0.40, "880", size=17,
                           bold=True, color=RED),
                   textbox(sl, 6.70, 4.96, 6.00, 0.40,
                           "The zero holds the tens place open.", size=18,
                           bold=True, color=CHALK)])),
        ]

    return hinge(
        prs, "Which number has NO tens?",
        "All four sound similar. Look at what sits in the tens column, then "
        "show me A, B, C or D.",
        draw,
        "Treating the zero as nothing",
        "Students who choose B are hearing eight hundred and eighty and "
        "matching the two eights. A zero is not nothing - it is doing a job, "
        "holding the tens place open so the 8 on its left stays in the "
        "hundreds. Take the zero out of 808 and the number becomes 88.",
        [
            "SAY:",
            "- Four numbers. Which one has 8 hundreds and no tens at all?",
            "- Look at the tens column in each one.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - 808 and 880 side by side in a chart.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        for index, (number, digits, note) in enumerate(
                ((808, ["8", "0", "8"], "8 hundreds, 0 tens, 8 ones"),
                 (880, ["8", "8", "0"], "8 hundreds, 8 tens, 0 ones"),
                 (88, ["", "8", "8"], "no hundreds at all - just 8 tens, 8 ones"))):
            x = 0.90 + index * 4.15
            V.pv_chart(sl, x, 2.30, HTO, rows=1, values=[digits], col_w=1.05,
                       size=32)
            textbox(sl, x - 0.30, 3.80, 3.75, 0.70, note, size=16, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 4.70, 11.60, 1.40,
                ["A zero is not nothing. It holds a place open.",
                 "Take the zero out of 808 and the 8 on the left drops down "
                 "into the tens - the number becomes 88.",
                 "Read the columns, not the sound of the number."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "The Job a Zero Does",
        "A zero holds a place open so the digits to its left stay put.",
        draw,
        [
            "SAY:",
            "- Look at 808. Eight hundreds, no tens, eight ones.",
            "- Now 880. Eight hundreds, eight tens, no ones.",
            "- They sound similar but the columns are completely different.",
            "- Watch what happens if I take the zero out of 808 altogether.",
            "",
            "DO:",
            "- Write 808 in a chart on the board and rub out the zero.",
            "- Ask what the number is now, and where the 8 went.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    V.pv_chart(sl, px + 0.85, py + 0.06, HTO, rows=1, values=[["4", "7", "6"]],
               col_w=0.95, size=28, head_size=17)
    textbox(sl, px + 0.22, py + 1.52, 4.60, 0.86,
            ["Step 1: 4 hundreds is 40 tens.",
             "Step 2: 40 tens and 7 tens is 47 tens.",
             "Step 3: the 6 ones do not move."],
            size=14, color=BLACK, space_after=5)
    textbox(sl, px + 0.22, py + 2.46, 4.60, 0.46,
            "476 = 47 tens and 6 ones", size=20, bold=True, color=GREEN,
            align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 2.96, 4.60, 0.40,
            "Copy the chart, then write the renaming underneath.", size=14,
            color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        made = []
        cell = w / 4.0
        for index, (digits, ring) in enumerate((("362", 0), ("508", 1),
                                                ("947", 2), ("870", 1))):
            bx = x + index * cell
            made.append(textbox(sl, bx, y, 0.44, 0.34, "(%s)" % "abcd"[index],
                                size=15, bold=True, color=CHALK))
            parts = V.numeral(sl, bx + 0.34, y - 0.02, digits, headers=HTO,
                              size=24)
            made += parts["digits"] + parts["labels"]
            made.append(V.ring(sl, parts["xs"][ring] + parts["digit_w"] / 2.0,
                               y + 0.22, parts["digit_w"] + 0.16, 0.60))
            made.append(textbox(sl, bx, y + 0.92, cell - 0.10, 0.34,
                                "worth ____", size=15, bold=True, color=CHALK))
        return made

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) Rename 384 as ____ tens and ____ ones.",
                         "(f) Rename 615 two different ways.",
                         "(g) 1 236 = ____ hundreds, ____ tens and ____ ones. "
                         "Now rename it as hundreds and ones."],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Renaming Numbers",
        ["Draw the chart", "Break a bigger place into smaller ones", "Count them all"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1",
             "blurb": "What is the ringed digit worth?", "draw": mild},
            {"tier": "warm", "label": "Part 2", "blurb": "Now rename the number",
             "draw": warm},
        ],
        "Copy each chart, then write the renaming underneath.",
        [
            "SAY:",
            "- Your turn, in your grid book.",
            "- Part 1: write what the ringed digit is worth. Say the whole value,",
            "  not just the digit.",
            "- Part 2 asks you to rename. Use the worked example on the left.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides.",
            "- Blocks on the tables for anyone who needs to build it.",
            "- Print the Enabling Scaffold for anyone who needs the chart drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) 300, (b) 0 - it is the tens place and there are",
            "none, (c) 7, (d) 70.",
            "Part 2 answers: (e) 38 tens and 4 ones. (f) 61 tens and 5 ones, or",
            "5 hundreds and 115 ones, or 6 hundreds 1 ten 5 ones. (g) 12",
            "hundreds, 3 tens and 6 ones; also 12 hundreds and 36 ones.",
            "",
            "WATCH FOR:",
            "- (b) is the one to check. A student who writes nothing has not yet",
            "  seen that a zero still names a place.",
        ],
    )


def _worked_2(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.34,
            "Renaming past the decimal point", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.pv_chart(sl, px + 1.15, py + 0.46, ["O", ".", "t", "h"], rows=1,
               values=[["2", ".", "4", "5"]], col_w=0.82, size=26,
               head_size=15)
    textbox(sl, px + 0.22, py + 1.86, 4.60, 0.86,
            ["Each place is ten times the one on its right.",
             "So 1 tenth is 10 hundredths, and 4 tenths is 40 hundredths.",
             "40 hundredths and 5 hundredths is 45 hundredths."],
            size=14, color=BLACK, space_after=4)
    textbox(sl, px + 0.22, py + 2.82, 4.60, 0.46,
            "2.45 = 2 ones and 45 hundredths", size=18, bold=True, color=GREEN,
            align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(h) Write the number with 6 hundreds, 0 tens and 3 "
                         "ones. What job is the zero doing?",
                         "(i) Which is larger, 407 or 470? Draw both in a chart "
                         "to prove it.",
                         "(j) Anna writes 5 hundreds and 0 ones as 50. Explain "
                         "her mistake and write the correct number."],
                        size=17, color=BLACK, space_after=5)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(k) Rename 3.7 as tenths, then as hundredths.",
                         "(l) Rename 1.256 as ones and thousandths. What is the "
                         "6 worth?",
                         "(m) Order 2.4, 2.45 and 2.405 from smallest to "
                         "largest, and place them on a number line from 2.4 to "
                         "2.5."],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): The Job of Zero",
        ["Read the columns", "Say what each digit is worth", "Then explain it"],
        "New move - renaming decimals", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Zero and comparing",
             "draw": warm},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: renaming and ordering decimals", "draw": spicy,
             "size": 16},
        ],
        "Draw a chart for every question. Explain your answers in words.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- Part 3 is about the zero. Every answer needs a sentence.",
            "- The tip box teaches the new move for the Extension: the same",
            "  renaming, but to the right of the decimal point.",
            "",
            "DO:",
            "- Ask two students to read their answer to (j) out loud at the end.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (h) 603 - the zero holds the tens place open.",
            "(i) 470 is larger; the 7 is in the tens place, not the ones.",
            "(j) Anna wrote 5 tens, not 5 hundreds. The number is 500.",
            "Extension: (k) 37 tenths, or 370 hundredths. (l) 1 one and 256",
            "thousandths; the 6 is worth 6 thousandths. (m) 2.4 < 2.405 < 2.45.",
            "",
            "WATCH FOR:",
            "- In (m), students who order by how many digits there are will put",
            "  2.405 last. Send them to the number line.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Place Value: Renaming Numbers and the Job of Zero",
    header_notes=[
        "SAY:",
        "- This week is all about place value.",
        "- Today: what each digit is worth, and how to group a number more than",
        "  one way.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 2, Session 1 of 5. This session is the foundation for the",
        "whole week - Sessions 2 and 4 both extend the same chart, left and",
        "then right.",
        "Have base ten blocks or MAB on the front bench, and a tub per table if",
        "you have enough.",
    ],
    review_focus="An Angle is a Measure of Turn",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Back to angles from last week.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Week 1 angles unit. Keep it brisk - this is",
        "recall, not new teaching.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Making 245",
    launch_materials="Base ten blocks (MAB): thousands, hundreds, tens, ones",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes. I need the blocks.",
        "",
        "DO:",
        "- Set out 2 hundred flats, 4 ten rods and 5 ones before the lesson.",
        "- A visualiser makes this much easier if you have one.",
    ],
    launch=launch,
    intention="We are learning to rename a number in different ways using place "
              "value.",
    criteria=["I can say what each digit in a number is worth.",
              "I can rename a number, such as 245 as 24 tens and 5 ones.",
              "I can explain the job a zero digit does in a number."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is reading a chart.",
        "The second is today's new move. The third is the reasoning, and it is",
        "what the second hinge question checks.",
    ],
    word_a="Place value",
    word_b="Rename",
    mini_a=mini_place_value,
    mini_b=mini_rename,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_place_value,
    vocab_b=vocab_rename,
    explore_title="Renaming Numbers and the Job of Zero",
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
        "- Keep blocks on the tables for anyone who needs to build it.",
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
    exit_questions=("Rename 528 as tens and ones.",
                    "Ben says the zero in 706 does nothing. Is Ben right? "
                    "Explain."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=19,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. The second one needs a reason.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "",
        "TEACHER NOTES:",
        "Answers: 52 tens and 8 ones. Ben is not right - the zero holds the",
        "tens place open. Without it the number would be 76.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Ben need",
        "  the zero re-teach again before Session 2.",
    ],
    reflect_criteria=["I can say what each digit in a number is worth.",
                      "I can rename a number in more than one way.",
                      "I can explain the job a zero digit does."],
    reflect_question="Turn and talk: how do you know a rename is still the same "
                     "number?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how you know a rename is still the",
        "  same number.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: the amount did not change, only the grouping.",
        "Tomorrow we take the same chart further left, past ten thousand.",
    ],
)
