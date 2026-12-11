"""
Session 4 - Tenths and Hundredths (Year 3/4, Term 4 Week 2).

Core descriptor: VC2M4N01 - recognise and extend the application of place value
to tenths and hundredths, and use the conventions of decimal notation to name
and represent decimals.

This is the biggest step of the week, and it is deliberately late: the same
chart, the same ten-times relationship, but now running to the right of the
point. Everything students did in Session 1 - what a place is worth, and
renaming - is done again on the other side.

Floor: VC2M2N02 - renaming, which is exactly what 0.25 as 25 hundredths is.
Ceiling: VC2M5N01 - thousandths, and ordering decimals on a number line.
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
        "Daily Review: Rounding to Estimate an Answer",
        "Round each number to the nearest ten first, then add. The best "
        "rounding gets you closest to the real answer.",
        [
            {"q": "Round 48", "a": "50", "draw": _round_line(40, 50, 48)},
            {"q": "Round 33", "a": "30", "draw": _round_line(30, 40, 33)},
            {"q": "So 48 + 33 is about...", "a": "80   (50 + 30)"},
            {"q": "The real answer is 81. Was the estimate good?",
             "a": "yes - only 1 away"},
        ],
        [
            "SAY:",
            "- Daily Review. Rounding to estimate an answer.",
            "- Round 48 to the nearest ten. Which ten is it closer to?",
            "- Round 33. Now add the two rounded numbers.",
            "- The real answer is 81. How close did we get?",
            "",
            "DO:",
            "- Point at the halfway mark on each line before they answer.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the estimate.",
            "CLICK 4 - how good the estimate was.",
            "",
            "TEACHER NOTES:",
            "One number rounded up and one rounded down, so the errors cancelled",
            "out. That is usually the best kind of rounding for addition.",
            "",
            "WATCH FOR:",
            "- Students rounding both numbers the same way out of habit rather",
            "  than looking at where each one sits.",
        ],
        question_size=17,
        answer_size=20,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, four digits, renaming across a zero
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Renaming Across a Zero"

FLUENCY_MODEL = dict(
    title="I Do: 4005 - 1637",
    icon_name="teacher",
    headers=THTO,
    top=["4", "0", "0", "5"],
    bottom=["1", "6", "3", "7"],
    steps=[
        {"ring": 3,
         "text": "Ones: 5 take away 7 is not enough, and both columns to the "
                 "left are zero."},
        {"above": {0: "3", 1: "10"}, "strike": [0],
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "4 thousands becomes 3 thousands and 10 hundreds."},
        {"above": {1: (1, "9"), 2: "10"}, "astrike": [(1, 0)],
         "flag": "Rename: 1 hundred becomes 10 tens.",
         "text": "10 hundreds becomes 9 hundreds and 10 tens."},
        {"above": {2: (1, "9"), 3: "15"}, "astrike": [(2, 0)], "strike": [3],
         "text": "10 tens becomes 9 tens and 15 ones."},
        {"ans": [(3, "8"), (2, "6"), (1, "3"), (0, "2")],
         "text": "Now subtract every column: 15-7, 9-3, 9-6, 3-1."},
    ],
    answer="4005 - 1637 = 2368",
    check="Check: 2368 + 1637 = 4005.",
    note_lines=[
        "SAY:",
        "- Zeros in the middle again. Same chain as yesterday.",
        "- Ones: 5 take away 7. Not enough. Tens are zero, hundreds are zero.",
        "- Go all the way to the thousands, then bring it back one column at a",
        "  time.",
        "",
        "DO:",
        "- Cross out and rewrite at every step.",
        "",
        "CLICK 1 - the problem in the ones column.",
        "CLICK 2 - renaming a thousand.",
        "CLICK 3 - renaming a hundred.",
        "CLICK 4 - renaming a ten.",
        "CLICK 5 - subtracting every column.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Second day on this. Most students should now start the chain without",
        "prompting - watch for who still needs the first move given to them.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 6002 - 3549",
    icon_name="whiteboard",
    headers=THTO,
    top=["6", "0", "0", "2"],
    bottom=["3", "5", "4", "9"],
    steps=[
        {"ring": 3,
         "text": "Ones: 2 take away 9 is not enough, and both columns to the "
                 "left are zero."},
        {"above": {0: "5", 1: "10"}, "strike": [0],
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "6 thousands becomes 5 thousands and 10 hundreds."},
        {"above": {1: (1, "9"), 2: "10"}, "astrike": [(1, 0)],
         "flag": "Rename: 1 hundred becomes 10 tens.",
         "text": "10 hundreds becomes 9 hundreds and 10 tens."},
        {"above": {2: (1, "9"), 3: "12"}, "astrike": [(2, 0)], "strike": [3],
         "text": "10 tens becomes 9 tens and 12 ones."},
        {"ans": [(3, "3"), (2, "5"), (1, "4"), (0, "2")],
         "text": "Now subtract every column: 12-9, 9-4, 9-5, 5-3."},
    ],
    answer="6002 - 3549 = 2453",
    check="Check: 2453 + 3549 = 6002.",
    note_lines=[
        "SAY:",
        "- Your turn. Start in the ones and run the chain.",
        "- Show every crossing out. Boards up when you have all four columns.",
        "",
        "DO:",
        "- 3 minutes. Give the time - this one is slow to write out.",
        "",
        "CLICK 1 - the problem in the ones column.",
        "CLICK 2 - renaming a thousand.",
        "CLICK 3 - renaming a hundred.",
        "CLICK 4 - renaming a ten.",
        "CLICK 5 - subtracting every column.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards that stopped after renaming the thousand. The chain has to",
        "  come all the way back to the ones before anything is subtracted.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Zeros in the Way",
    worked=dict(
        headers=THTO,
        top=["7", "0", "0", "2"],
        bottom=["4", "3", "6", "8"],
        answer=["2", "6", "3", "4"],
        above={0: "6", 1: (1, "9"), 2: (1, "9"), 3: "12"},
        strikes=(0, 3),
        caption="7002 - 4368 = 2634",
        hints=[
            "If the column to the left is zero, keep going left.",
            "Then bring the renaming back, one column at a time.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("500 - 236", "264"),
        ("604 - 275", "329"),
        ("4002 - 1568", "2434"),
        ("8050 - 3627", "4423"),
        ("9004 - 5237", "3767"),
        ("7000 - 3486", "3514"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Every one of these has a zero in the way.",
        "- Number 1 is three digits to start you off.",
        "- Number 4 only needs a short chain. Read it before you start.",
        "",
        "DO:",
        "- 10 minutes. Reveal the answers one at a time and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 4 is the odd one out - the tens are not zero, so the chain is",
        "shorter. Students who run the full chain anyway have stopped reading.",
    ],
    footer="Show every rename, one column at a time.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.tenths_bar(
                sl, 1.30, 2.40, 10.70, 0.80, 0)),
            capture(sl, lambda: V.tenths_bar(
                sl, 1.30, 2.40, 10.70, 0.80, 3,
                label="3 of the 10 equal pieces are shaded")),
            capture(sl, lambda: V.rename_row(
                sl, 3.20, 3.90, ["three tenths"], size=24, box_w=3.20,
                box_h=0.72)),
            capture(sl, lambda: V.rename_row(
                sl, 7.00, 3.90, ["0.3"], size=28, box_w=3.20, box_h=0.72)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.10, 10.10,
                "One whole cut into ten equal pieces. Each piece is one tenth.",
                size=22, h=0.70)),
        ]

    return built(
        prs, "One Whole, Cut Into Ten", "materials", draw,
        [
            "SAY:",
            "- Here is one whole strip.",
            "- I am cutting it into ten equal pieces. Watch - three are shaded.",
            "- What could we call those three pieces? Three tenths.",
            "- And this is how we write it. Zero point three.",
            "",
            "DO:",
            "- Fold a real paper strip into ten and colour three parts.",
            "- Ask why the pieces have to be equal.",
            "",
            "CLICK 1 - the whole strip in ten pieces.",
            "CLICK 2 - three pieces shaded.",
            "CLICK 3 - what we call it.",
            "CLICK 4 - how we write it.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Equal is the word to press on. Ten pieces that are not equal are",
            "not tenths.",
        ],
        prompt="One whole strip. Watch what happens when I cut it up.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_tenth(sl, cx, top, cw, ch):
    V.tenths_bar(sl, cx - 1.85, top + 0.66, 3.70, 0.50, 1, label="0.1")


def mini_hundredth(sl, cx, top, cw, ch):
    V.hundredths_grid(sl, cx - 0.75, top + 0.34, 1.50, shaded_tenths=0,
                      shaded_hundredths=1, label="0.01")


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Tenth. One of ten equal pieces of a whole.",
    "- Hundredth. One of a hundred equal pieces of the same whole.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Point at how much smaller one hundredth is than one tenth.",
    "",
    "TEACHER NOTES:",
    "The grid and the bar are the same whole. That is what makes the size",
    "difference between a tenth and a hundredth visible.",
]


def vocab_tenth(prs):
    def example(sl, x, y, w, h):
        V.tenths_bar(sl, x + 0.30, y + 0.40, 4.70, 0.70, 3,
                     label="3 tenths shaded")
        V.chart_shapes(V.pv_chart(sl, x + 1.30, y + 1.42, DEC, rows=1,
                                  values=[["0", ".", "3", ""]], col_w=0.72,
                                  size=22, head_size=14, head_h=0.40,
                                  row_h=0.62))

    def nonexample(sl, x, y, w, h):
        made = []
        widths = [0.80, 0.30, 0.55, 0.70, 0.42, 0.60, 0.35, 0.48, 0.30, 0.20]
        cx = x + 0.30
        for i, wd in enumerate(widths):
            cell = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, y + 0.40, wd, 0.70)
            cell.fill.solid()
            cell.fill.fore_color.rgb = (V.PLACE_COLOUR["t"] if i < 3
                                        else V.WHITE)
            cell.line.color.rgb = CHALK
            cell.line.width = Pt(1.25)
            cx += wd
        textbox(sl, x + 0.20, y + 1.34, 4.90, 0.70,
                "Ten pieces, but they are not equal - so these are not tenths.",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Tenth",
        "A tenth is one of ten EQUAL pieces of one whole. We write tenths in "
        "the first place after the decimal point.",
        ["The whole is cut into ten equal pieces.",
         "Three of them are shaded, so that is 3 tenths, written 0.3."],
        ["This whole is cut into ten pieces, but they are different sizes.",
         "Tenths have to be equal, so these are not tenths."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A tenth is one of ten equal pieces of one whole.",
            "- Look at the chart. Tenths sit in the first place after the point.",
            "- Now the non-example. Count the pieces - there are ten.",
            "- But are they the same size? So are they tenths?",
            "",
            "DO:",
            "- Fold one paper strip into ten equal parts and tear another one",
            "  roughly into ten. Hold both up.",
            "",
            "TEACHER NOTES:",
            "Equal is the whole definition. Students who accept the non-example",
            "are counting pieces instead of comparing them.",
        ],
    )


def vocab_hundredth(prs):
    def example(sl, x, y, w, h):
        V.hundredths_grid(sl, x + 0.55, y + 0.20, 1.70, shaded_tenths=2,
                          shaded_hundredths=5, label="0.25")
        textbox(sl, x + 2.60, y + 0.50, 2.60, 1.10,
                ["2 whole columns are 2 tenths.",
                 "5 single squares are 5 hundredths.",
                 "Altogether: 25 hundredths."],
                size=15, color=BLACK, space_after=5)

    def nonexample(sl, x, y, w, h):
        V.hundredths_grid(sl, x + 0.55, y + 0.20, 1.70, shaded_tenths=0,
                          shaded_hundredths=25, label=None)
        textbox(sl, x + 2.50, y + 0.44, 2.70, 1.30,
                "Shading 25 squares one after another still gives 25 "
                "hundredths - but it hides the 2 tenths inside it.",
                size=15, bold=True, color=RED)
        textbox(sl, x + 0.20, y + 2.06, 4.90, 0.40,
                "Fill whole columns first so the tenths can be seen.", size=15,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Hundredth",
        "A hundredth is one of a hundred equal pieces of one whole. Ten "
        "hundredths make one tenth.",
        ["Each whole column of the grid is one tenth.",
         "Each single square is one hundredth, so 0.25 is 2 tenths and 5 "
         "hundredths."],
        ["The same 25 squares, shaded in a line.",
         "It is still 25 hundredths, but you can no longer see the 2 tenths."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A hundredth is one of a hundred equal pieces.",
            "- Look at the grid. One whole column is ten squares - that is one",
            "  tenth.",
            "- So 0.25 is two whole columns and five more squares.",
            "- The non-example shades the same 25 squares, but scattered.",
            "",
            "DO:",
            "- Colour a hundred grid on the board, filling columns first.",
            "",
            "TEACHER NOTES:",
            "Ten hundredths make one tenth. That is the same ten-times",
            "relationship as every other pair of places.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.chart_shapes(V.pv_chart(
                sl, 3.30, 2.05, ["H", "T", "O"], rows=1,
                values=[["", "", "0"]], col_w=1.10, size=30))),
            capture(sl, lambda: (
                V.chart_shapes(V.pv_chart(
                    sl, 6.60, 2.05, [".", "t"], rows=1, values=[[".", "3"]],
                    col_w=1.10, size=30))
                + V.rename_arrow(sl, 6.10, 3.55, 0.90,
                                 "ten times smaller each step",
                                 direction="right", size=15))),
            capture(sl, lambda: V.tenths_bar(
                sl, 1.30, 4.30, 10.70, 0.70, 3,
                label="3 of the 10 equal pieces")),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.60, 10.10,
                "Every place is ten times smaller than the one on its left.",
                size=21, h=0.70)),
        ]

    return built(
        prs, "The Chart Keeps Going Right", "teacher", draw,
        [
            "SAY:",
            "- Here is our chart, ending at the ones.",
            "- Now watch. We put a point down, and keep going right.",
            "- The next place is tenths. Each step right is ten times smaller.",
            "- Three tenths. Here it is on the bar underneath.",
            "",
            "DO:",
            "- Point at hundreds, tens, ones and say ten times smaller each",
            "  time, then keep the pattern going past the point.",
            "",
            "CLICK 1 - the chart up to the ones.",
            "CLICK 2 - the point and the tenths place.",
            "CLICK 3 - three tenths on the bar.",
            "CLICK 4 - the pattern.",
            "",
            "TEACHER NOTES:",
            "The decimal point does not separate two different systems. It just",
            "marks where the ones place is.",
        ],
        prompt="What happens if we keep the chart going past the ones?",
    )


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.hundredths_grid(
                sl, 1.20, 2.15, 2.40, shaded_tenths=1, shaded_hundredths=0,
                label="1 column = 1 tenth = 0.1")),
            capture(sl, lambda: V.hundredths_grid(
                sl, 4.40, 2.15, 2.40, shaded_tenths=0, shaded_hundredths=1,
                label="1 square = 1 hundredth = 0.01")),
            capture(sl, lambda: V.hundredths_grid(
                sl, 7.60, 2.15, 2.40, shaded_tenths=2, shaded_hundredths=5,
                label="2 tenths and 5 hundredths = 0.25")),
            capture(sl, lambda: (
                V.chart_shapes(V.pv_chart(
                    sl, 10.55, 2.30, DEC, rows=1,
                    values=[["0", ".", "2", "5"]], col_w=0.62, size=20,
                    head_size=13, head_h=0.34, row_h=0.54))
                + V.money_row(sl, 10.55, 3.55, 2, 75, size=22, box_w=0.98,
                              box_h=0.60))),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.30, 10.10,
                "Ten hundredths make one tenth - so 0.25 is 25 hundredths.",
                size=21, h=0.70)),
        ]

    return built(
        prs, "Cutting a Tenth Into Ten", "teacher", draw,
        [
            "SAY:",
            "- Here is a whole, cut into a hundred squares.",
            "- One whole column is ten squares. That is one tenth.",
            "- One single square is one hundredth. Much smaller.",
            "- Two columns and five squares. Two tenths and five hundredths.",
            "- We write that 0.25. And you have seen it before - two dollars",
            "  seventy-five is written the same way.",
            "",
            "DO:",
            "- Cut a paper tenth strip into ten with the class watching.",
            "- Hold up a real coin and say what part of a dollar it is.",
            "",
            "CLICK 1 - one tenth as a column.",
            "CLICK 2 - one hundredth as a square.",
            "CLICK 3 - two tenths and five hundredths.",
            "CLICK 4 - written as a decimal, and as money.",
            "CLICK 5 - the renaming.",
            "",
            "TEACHER NOTES:",
            "Money is the version students already meet outside school. Say the",
            "difference out loud: 2.75 metres is two point seven five metres,",
            "but $2.75 is two dollars seventy-five.",
        ],
        prompt="Now we cut one of those tenths into ten pieces of its own.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "0.3 is bigger"), ("B", "0.30 is bigger"),
               ("C", "they are the same"), ("D", "you cannot tell")]

    def draw(sl):
        textbox(sl, 0.95, 2.05, 11.45, 0.52, "0.3        or        0.30",
                size=34, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.70, 2.65, 0.98, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.76, 0.55, 0.40, letter, size=19, bold=True,
                    color=V.BLUE)
            textbox(sl, x + 0.10, 2.70, 2.45, 0.98, value, size=16, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2 * 2.85 + 1.325, 3.19, 2.80, 1.12,
                        color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.86, 5.55,
                                  "C - 3 tenths is 30 hundredths.", size=21,
                                  h=0.62))),
            capture(sl, lambda: (
                V.hundredths_grid(sl, 7.20, 3.78, 1.10, shaded_tenths=3,
                                  shaded_hundredths=0, label="0.3")
                + V.hundredths_grid(sl, 9.00, 3.78, 1.10, shaded_tenths=3,
                                    shaded_hundredths=0, label="0.30")
                + [textbox(sl, 10.50, 4.02, 2.20, 0.72,
                           "the same amount shaded", size=16, bold=True,
                           color=CHALK)])),
        ]

    return hinge(
        prs, "Which is bigger, 0.3 or 0.30?",
        "Think about how much of the whole each one shades.",
        draw,
        "Counting digits instead of comparing amounts",
        "Students who choose B are using a whole-number rule: more digits "
        "means a bigger number. It does not hold to the right of the point. "
        "3 tenths and 30 hundredths shade exactly the same part of the whole, "
        "because ten hundredths make one tenth.",
        [
            "SAY:",
            "- 0.3 or 0.30. Which one is bigger?",
            "- Careful. Think about how much of the whole each one shades.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - both amounts shaded on a grid.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        V.tenths_bar(sl, 1.10, 2.75, 4.80, 0.75, 3, label="0.3 - three tenths")
        V.hundredths_grid(sl, 7.40, 2.05, 1.95, shaded_tenths=3,
                          shaded_hundredths=0, label="0.30 - thirty hundredths")
        textbox(sl, 0.95, 4.34, 11.60, 1.05,
                ["Both pictures shade the same part of the whole.",
                 "Three tenths is thirty hundredths, because ten hundredths "
                 "make one tenth.",
                 "Extra zeros on the end of a decimal do not add anything."],
                size=19, color=BLACK, space_after=5)
        V.compare_row(sl, 2.60, 5.52, 8.10, ["0.3", "0.30", "0.300"], size=26,
                      symbol="=", gap=0.60)

    return reteach(
        prs, "Zeros on the End of a Decimal",
        "Extra zeros to the right of a decimal do not change its size.",
        draw,
        [
            "SAY:",
            "- Three tenths on the bar. Thirty hundredths on the grid.",
            "- Put your finger on each one. Is the same amount coloured in?",
            "- Yes. So 0.3 and 0.30 are the same number.",
            "- Adding a zero on the end just cuts each piece into smaller ones.",
            "",
            "DO:",
            "- Colour 0.3 on a tenths bar and 0.30 on a hundred grid, side by",
            "  side, and hold them together.",
            "- Ask what 0.300 would look like.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    items = [(4, 0, "0.4", "4 tenths"), (0, 7, "0.07", "7 hundredths"),
             (3, 6, "0.36", "3 tenths and 6 hundredths"),
             (5, 0, "0.5", "5 tenths, or 50 hundredths")]

    def draw(sl):
        for index, (tenths, hundredths, value, words) in enumerate(items):
            V.hundredths_grid(sl, 0.90 + index * 3.10, 2.10, 1.90,
                              shaded_tenths=tenths,
                              shaded_hundredths=hundredths)
        steps = []
        for index, (tenths, hundredths, value, words) in enumerate(items):
            steps.append(capture(sl, lambda index=index, value=value,
                                 words=words: (
                [textbox(sl, 0.70 + index * 3.10, 4.20, 2.30, 0.50, value,
                         size=28, bold=True, color=GREEN,
                         align=PP_ALIGN.CENTER),
                 textbox(sl, 0.55 + index * 3.10, 4.74, 2.60, 0.70, words,
                         size=15, bold=True, color=CHALK,
                         align=PP_ALIGN.CENTER)])))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.70, 10.10,
            "Count the whole columns first, then the single squares.", size=21,
            h=0.66)))
        return steps

    return built(
        prs, "We Do: Reading Decimals From a Grid", "turntalk", draw,
        [
            "SAY:",
            "- Four grids. Count the whole columns first, then the singles.",
            "- The first one. How many whole columns? Four. So four tenths.",
            "- The second has no whole columns at all. What does that mean?",
            "- Turn and talk about the third before I reveal it.",
            "",
            "DO:",
            "- Turn and talk before each reveal.",
            "- Ask for the words and the digits every time.",
            "",
            "CLICK 1 - the first grid.",
            "CLICK 2 - the second grid.",
            "CLICK 3 - the third grid.",
            "CLICK 4 - the fourth grid.",
            "CLICK 5 - how to read a grid.",
            "",
            "TEACHER NOTES:",
            "The second one is the important one: no tenths at all, so a zero",
            "goes in the tenths place. Same job as the zero in Session 1.",
        ],
        prompt="Count the whole columns, then the single squares.",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    grids = [("A", 2, 0), ("B", 0, 25), ("C", 2, 5), ("D", 5, 2)]

    def draw(sl):
        for index, (letter, tenths, hundredths) in enumerate(grids):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.10, 2.65, 2.25, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.10, 2.15, 0.55, 0.40, letter, size=19, bold=True,
                    color=V.BLUE)
            V.hundredths_grid(sl, x + 0.78, 2.32, 1.70,
                              shaded_tenths=tenths,
                              shaded_hundredths=hundredths)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2 * 2.85 + 1.325, 3.22, 2.80, 2.40,
                        color=GREEN)]
                + V.answer_banner(sl, 0.80, 4.45, 5.55, "C - 0.25.", size=22,
                                  h=0.62))),
            capture(sl, lambda: (
                V.chart_shapes(V.pv_chart(
                    sl, 6.80, 4.40, DEC, rows=1, values=[["0", ".", "2", "5"]],
                    col_w=0.68, size=20, head_size=13, head_h=0.32,
                    row_h=0.50))
                + [textbox(sl, 9.30, 4.52, 3.30, 0.70,
                           "2 whole columns and 5 more squares.", size=17,
                           bold=True, color=CHALK)])),
        ]

    return hinge(
        prs, "Which grid shows 0.25?",
        "Count the whole columns first. Show me A, B, C or D.",
        draw,
        "Reading 0.25 as twenty-five of something",
        "Students who choose B have shaded 25 squares in a row without "
        "separating the tenths from the hundredths - the amount is right but "
        "the reading is not, and it hides the 2 in the tenths place. Students "
        "who choose D have swapped the digits, reading 0.25 as 5 tenths and 2 "
        "hundredths.",
        [
            "SAY:",
            "- Four grids. Only one of them shows 0.25 the way we read it.",
            "- Count the whole columns first, then the single squares.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board. B and D tell you different things.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - 0.25 in a place-value chart.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        V.hundredths_grid(sl, 1.40, 2.25, 2.40, shaded_tenths=2,
                          shaded_hundredths=5, label="0.25")
        textbox(sl, 4.30, 2.40, 3.40, 1.90,
                ["Count the whole columns: 2.",
                 "That is 2 tenths.",
                 "Now count the leftover squares: 5.",
                 "That is 5 hundredths.",
                 "So 0.25 - two tenths, five hundredths."],
                size=17, color=BLACK, space_after=6)
        V.chart_shapes(V.pv_chart(sl, 8.30, 2.40, DEC, rows=1,
                                  values=[["0", ".", "2", "5"]], col_w=0.90,
                                  size=26, head_size=15, head_h=0.42,
                                  row_h=0.66))
        textbox(sl, 0.95, 4.95, 11.60, 1.30,
                ["The tenths digit and the hundredths digit are not the same "
                 "thing.",
                 "0.25 is two tenths and five hundredths. 0.52 is five tenths "
                 "and two hundredths.",
                 "Fill whole columns first and the two are impossible to mix "
                 "up."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Reading a Decimal From a Grid",
        "Whole columns are tenths. Single squares are hundredths.",
        draw,
        [
            "SAY:",
            "- Count the whole columns first. Two. That is two tenths.",
            "- Now the squares that are left. Five. Five hundredths.",
            "- So the digits are 2 then 5. Zero point two five.",
            "- If you shade the squares scattered around, you cannot see that.",
            "",
            "DO:",
            "- Shade 0.25 on a hundred grid with the class, filling columns",
            "  first, then do 0.52 underneath it.",
            "- Ask what is different about the two pictures.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    V.hundredths_grid(sl, px + 0.30, py + 0.06, 1.55, shaded_tenths=3,
                      shaded_hundredths=4)
    textbox(sl, px + 2.10, py + 0.16, 2.75, 1.40,
            ["Step 1: count whole columns - 3.",
             "Step 2: count leftover squares - 4.",
             "Step 3: 3 tenths, 4 hundredths."],
            size=14, color=BLACK, space_after=5)
    V.chart_shapes(V.pv_chart(sl, px + 1.05, py + 1.80, DEC, rows=1,
                              values=[["0", ".", "3", "4"]], col_w=0.68,
                              size=20, head_size=13, head_h=0.32, row_h=0.52))
    textbox(sl, px + 0.22, py + 2.72, 4.60, 0.46, "0.34", size=24, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 3.22, 4.60, 0.36,
            "Copy the grid, then write the decimal in a chart.", size=14,
            color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        made = []
        cell = w / 4.0
        for index, shaded in enumerate((2, 5, 7, 9)):
            bx = x + index * cell
            made += V.tenths_bar(sl, bx + 0.06, y + 0.30, cell - 0.24, 0.42,
                                 shaded)
            made.append(textbox(sl, bx, y, cell - 0.10, 0.30,
                                "(%s)" % "abcd"[index], size=15, bold=True,
                                color=CHALK))
            made.append(textbox(sl, bx, y + 0.86, cell - 0.10, 0.32,
                                "0.____", size=17, bold=True, color=CHALK))
        return made

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) Write the decimal for 6 tenths, and for 6 "
                         "hundredths.",
                         "(f) What is each digit worth in 0.47? Draw a chart.",
                         "(g) Rename 0.8 as hundredths. Rename 0.65 as "
                         "hundredths."],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Tenths and Hundredths",
        ["Count whole columns", "Count leftover squares", "Write the decimal"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Tenths on a bar",
             "draw": mild},
            {"tier": "warm", "label": "Part 2", "blurb": "Now hundredths too",
             "draw": warm},
        ],
        "Draw the grid or the bar for every question before you write.",
        [
            "SAY:",
            "- Your turn, in your grid book.",
            "- Part 1: count the shaded pieces and write the decimal.",
            "- Part 2 uses hundredths as well. Draw a chart every time.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides.",
            "- Hundred grids on the tables for anyone who needs to shade.",
            "- Print the Enabling Scaffold for anyone who needs grids drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) 0.2, (b) 0.5, (c) 0.7, (d) 0.9.",
            "Part 2 answers: (e) 0.6 and 0.06. (f) the 4 is 4 tenths, the 7 is",
            "7 hundredths. (g) 0.8 is 80 hundredths; 0.65 is 65 hundredths.",
            "",
            "WATCH FOR:",
            "- (e) is the sorter. A student who writes 0.6 for both has not yet",
            "  separated the two places.",
        ],
    )


def _worked_2(sl, px, py):
    V.chart_shapes(V.pv_chart(sl, px + 0.60, py + 0.30, ["O", ".", "t", "h", "th"],
                              rows=1, values=[["1", ".", "2", "5", "6"]],
                              col_w=0.78, size=22, head_size=13, head_h=0.36,
                              row_h=0.58))
    textbox(sl, px + 0.22, py + 1.46, 4.60, 1.10,
            ["Thousandths are ten times smaller again.",
             "So 1.256 is 1 one, 2 tenths, 5 hundredths and 6 thousandths.",
             "That is also 1 one and 256 thousandths."],
            size=14, color=BLACK, space_after=4)
    textbox(sl, px + 0.22, py + 2.62, 4.60, 0.46,
            "The 6 is worth 6 thousandths", size=17, bold=True, color=GREEN,
            align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(h) Write $3.45 as dollars and cents, then say what "
                         "the 4 and the 5 are worth.",
                         "(i) A ribbon is 1.5 metres long. Write that as metres "
                         "and tenths of a metre.",
                         "(j) Which is longer, 0.7 m or 0.68 m? Draw a grid for "
                         "each to prove it."],
                        size=17, color=BLACK, space_after=5)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(k) What is each digit worth in 2.408? Write it in a "
                         "chart.",
                         "(l) Order 0.5, 0.45, 0.405 and 0.54 from smallest to "
                         "largest.",
                         "(m) Draw a number line from 0.4 to 0.5 and place "
                         "0.45, 0.405 and 0.48 on it. Justify each one."],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Decimals in Real Life",
        ["Read the place", "Say what the digit is worth", "Then compare"],
        "New move - thousandths", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Money and measures",
             "draw": warm},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: thousandths and ordering", "draw": spicy,
             "size": 16},
        ],
        "Draw a chart or a grid for every question. Explain your comparisons.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- Part 3 uses decimals the way you already meet them - money and",
            "  measuring.",
            "- The tip box adds a third place after the point: thousandths.",
            "",
            "DO:",
            "- Have real coins or a tape measure available for Part 3.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (h) 3 dollars and 45 cents; the 4 is 4 tenths of a",
            "dollar and the 5 is 5 hundredths. (i) 1 metre and 5 tenths of a",
            "metre. (j) 0.7 m is longer - 0.7 is 70 hundredths, 0.68 is 68.",
            "Extension: (k) 2 ones, 4 tenths, 0 hundredths, 8 thousandths.",
            "(l) 0.405 < 0.45 < 0.5 < 0.54. (m) 0.405 sits just past 0.4; 0.45",
            "is halfway; 0.48 is closer to 0.5.",
            "",
            "WATCH FOR:",
            "- In (l), students who order by digit count will put 0.405 last.",
            "  Send them to the number line in (m).",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Place Value: Tenths and Hundredths",
    header_notes=[
        "SAY:",
        "- We have taken the chart left, past ten thousand.",
        "- Today we take it the other way - to the right of the ones.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 2, Session 4 of 5. This is the biggest step of the week.",
        "It is the same system as Session 1, so keep saying so: each place is",
        "ten times the one on its right, and that keeps working past the point.",
        "You need paper strips to fold into ten, and printed hundred grids.",
    ],
    review_focus="Rounding to Estimate an Answer",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Rounding numbers to estimate an answer.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the addition and subtraction work. The thinking",
        "here is the same as Tuesday's estimating - how precise do we need to",
        "be, and which rounding gets closest.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: One Whole, Cut Into Ten",
    launch_materials="Paper strips to fold into ten, and printed hundred grids",
    launch_notes=[
        "SAY:",
        "- For the Launch you need a paper strip each.",
        "",
        "DO:",
        "- Cut one strip per student before the lesson, about 30 cm long.",
        "- Have hundred grids printed for the second half.",
    ],
    launch=launch,
    intention="We are learning to read and write tenths and hundredths using "
              "place value.",
    criteria=["I can shade tenths on a bar and say how many are shaded.",
              "I can read and write a decimal and say what each digit is worth.",
              "I can rename a decimal, such as 0.25 as 25 hundredths."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is counting shaded",
        "pieces. The second is today's new notation. The third is renaming, and",
        "it is the same move as Session 1 on the other side of the point.",
    ],
    word_a="Tenth",
    word_b="Hundredth",
    mini_a=mini_tenth,
    mini_b=mini_hundredth,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_tenth,
    vocab_b=vocab_hundredth,
    explore_title="Tenths and Hundredths",
    explore_notes=[
        "SAY:",
        "- For the Explore you need a hundred grid, your whiteboard and your",
        "  grid book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the bars and grids already drawn.",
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
    exit_questions=("What is the 7 worth in 0.37?",
                    "Sam says 0.45 is bigger than 0.5 because it has more "
                    "digits. Is Sam right? Explain."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. The second one needs a reason.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "",
        "TEACHER NOTES:",
        "Answers: 7 hundredths. Sam is not right - 0.5 is 50 hundredths and",
        "0.45 is only 45 hundredths.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Sam are",
        "  still using a whole-number rule and need the grid again.",
    ],
    reflect_criteria=["I can shade tenths on a bar and say how many.",
                      "I can read a decimal and say what each digit is worth.",
                      "I can rename a decimal, such as 0.25 as 25 hundredths."],
    reflect_question="Turn and talk: how many hundredths make one tenth?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how many hundredths make one tenth.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: ten - the same ten-times relationship as every other pair",
        "of places.",
        "Tomorrow we put the whole week together.",
    ],
)
