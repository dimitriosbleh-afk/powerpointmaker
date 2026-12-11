"""Week 8, Session 1 - Comparing and Ordering Fractions (Year 6)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture, div_frame,
    div_quotient, div_rename, icon, rename_flag, step_chip, textbox, vocab_card,
)
import _frac_vis as V
from _w8f_common import (
    array_grid, built, column_answer, column_frame, column_rename, hinge, reteach,
)

SESSION = 1


# ======================================================================================
# Daily Review - the four operations
# ======================================================================================

def dr_model(prs):
    x, y = 3.60, 2.55

    def draw(sl):
        column_frame(sl, x, y, ["H", "T", "O"], ["4", "2", "5"], ["1", "6", "8"], "+")
        return [
            capture(sl, lambda: (
                column_answer(sl, x, y, 2, "3"),
                column_rename(sl, x, y, 1, "1"),
                textbox(sl, 7.60, 2.30, 5.10, 0.80,
                        "5 ones and 8 ones is 13 ones. Write 3 ones and rename "
                        "1 ten into the tens column.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                column_answer(sl, x, y, 1, "9"),
                textbox(sl, 7.60, 3.30, 5.10, 0.80,
                        "The renamed 1 ten, 2 tens and 6 tens is 9 tens.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                column_answer(sl, x, y, 0, "5"),
                textbox(sl, 7.60, 4.20, 5.10, 0.80,
                        "4 hundreds and 1 hundred is 5 hundreds.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(sl, 7.60, 5.15, 5.10,
                                                "425 + 168 = 593", size=28)),
        ]

    return built(prs, "Daily Review: 425 + 168", "teacher", draw, [
        "SAY:",
        "- Daily Review first. The four operations, not today's fractions.",
        "- Line the place value up, then start in the ones column.",
        "",
        "DO:",
        "- Work through it on the board as you click.",
        "",
        "CLICK 1 - ones: 13 ones, write 3 and rename 1 ten.",
        "CLICK 2 - tens: 1 plus 2 plus 6 is 9 tens.",
        "CLICK 3 - hundreds: 4 plus 1 is 5 hundreds.",
        "CLICK 4 - the answer.",
        "",
        "TEACHER NOTES:",
        "Say rename, not carry. The 1 changes unit, it does not move.",
    ], prompt="Start in the ones column. Rename when a column goes past 9.")


def dr_turn_a(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                array_grid(sl, 1.40, 2.45, 8, 7, cell=0.34, split_after=5),
                textbox(sl, 0.55, 2.45, 0.80, 1.70, "5", size=26, bold=True,
                        color=ORANGE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE),
                textbox(sl, 0.55, 4.15, 0.80, 0.68, "2", size=26, bold=True,
                        color=BLUE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE),
                textbox(sl, 1.40, 2.05, 2.72, 0.36, "8 in each row", size=16,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: textbox(
                sl, 5.10, 2.55, 7.40, 0.60, "5 rows of 8  =  40", size=28, bold=True,
                color=ORANGE)),
            capture(sl, lambda: textbox(
                sl, 5.10, 3.45, 7.40, 0.60, "2 rows of 8  =  16", size=28, bold=True,
                color=BLUE)),
            capture(sl, lambda: V.answer_banner(sl, 5.10, 4.45, 6.10,
                                                "40 + 16 = 56,  so 7 x 8 = 56",
                                                size=26)),
        ]

    return built(prs, "Your turn: 7 x 8", "whiteboard", draw, [
        "SAY:",
        "- Your turn on whiteboards. 7 times 8.",
        "- If the fact does not come straight away, split the 7 into 5 and 2.",
        "",
        "DO:",
        "- 45 seconds, then chin it. Scan before you click.",
        "",
        "CLICK 1 - the array, split into 5 rows and 2 rows.",
        "CLICK 2 - 5 rows of 8 is 40.",
        "CLICK 3 - 2 rows of 8 is 16.",
        "CLICK 4 - 40 and 16 is 56.",
        "",
        "WATCH FOR:",
        "- Students who recall 56 straight away. Ask them for 6 times 8 as well.",
    ], prompt="Split the 7 into 5 and 2, multiply each part, then add.")


def dr_turn_b(prs):
    x, y = 1.60, 3.00

    def draw(sl):
        div_frame(sl, x, y, "6", ["8", "4"], headers=["T", "O"])
        return [
            capture(sl, lambda: (
                div_quotient(sl, x, y, 0, "1"),
                textbox(sl, 6.10, 2.25, 6.40, 0.70,
                        "8 tens divided by 6 is 1 ten. There are 2 tens left over.",
                        size=20, color=BLACK),
            )),
            capture(sl, lambda: (
                div_rename(sl, x, y, 1, "2"),
                rename_flag(sl, 1.20, 4.75, "2 tens become 20 ones", w=3.90),
                textbox(sl, 6.10, 3.10, 6.40, 0.80,
                        "Rename the 2 tens as 20 ones. 20 ones and 4 ones is "
                        "24 ones.", size=20, color=BLACK),
            )),
            capture(sl, lambda: (
                div_quotient(sl, x, y, 1, "4"),
                textbox(sl, 6.10, 4.05, 6.40, 0.70,
                        "24 ones divided by 6 is 4 ones.", size=20, color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(sl, 6.10, 5.05, 6.10, "84 / 6 = 14",
                                                size=30)),
        ]

    return built(prs, "Your turn: 84 divided by 6", "whiteboard", draw, [
        "SAY:",
        "- Your turn. 84 shared into 6 equal groups.",
        "- Start in the tens column, and rename whatever is left over.",
        "",
        "DO:",
        "- 60 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - 8 tens divided by 6 is 1 ten, 2 tens left.",
        "CLICK 2 - rename 2 tens as 20 ones, so the ones column holds 24.",
        "CLICK 3 - 24 ones divided by 6 is 4 ones.",
        "CLICK 4 - the answer, 14.",
        "",
        "TEACHER NOTES:",
        "This is the same renaming move students use in the fluency slides next.",
    ], prompt="Use the division bracket. Rename what is left over.")


# ======================================================================================
# Number Fluency - decimal division
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 7.5 ÷ 3",
    icon_name="teacher",
    divisor="3",
    digits=["7", ".", "5"],
    headers=["O", "", "t"],
    quotient=["2", ".", "5"],
    steps=[
        dict(q=(1, "."),
             text="The decimal point goes straight up first, above the point in "
                  "the dividend."),
        dict(q=(0, "2"),
             text="7 ones divided by 3 is 2 ones. There is 1 one left over."),
        dict(rn=(2, "1"), flag="1 one becomes 10 tenths",
             text="Rename that 1 one as 10 tenths. 10 tenths and 5 tenths is "
                  "15 tenths."),
        dict(q=(2, "5"), text="15 tenths divided by 3 is 5 tenths."),
    ],
    answer="7.5 ÷ 3 = 2.5",
    check="Check: 2.5 x 3 = 7.5",
    note_lines=[
        "SAY:",
        "- Watch me. 7 point 5 divided by 3, set out in the division bracket.",
        "- The point goes straight up before I divide anything.",
        "- When something is left over, I RENAME it into the next column.",
        "",
        "CLICK 1 - the point goes straight up.",
        "CLICK 2 - 7 ones divided by 3 is 2 ones, 1 one left over.",
        "CLICK 3 - rename 1 one as 10 tenths, so the tenths column holds 15.",
        "CLICK 4 - 15 tenths divided by 3 is 5 tenths.",
        "CLICK 5 - the answer, 2 point 5.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. 1 one becomes 10 tenths.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 9.6 ÷ 8",
    icon_name="whiteboard",
    divisor="8",
    digits=["9", ".", "6"],
    headers=["O", "", "t"],
    quotient=["1", ".", "2"],
    steps=[
        dict(q=(1, "."), text="Point straight up first."),
        dict(q=(0, "1"),
             text="9 ones divided by 8 is 1 one. There is 1 one left over."),
        dict(rn=(2, "1"), flag="1 one becomes 10 tenths",
             text="Rename the 1 one as 10 tenths. 10 and 6 is 16 tenths."),
        dict(q=(2, "2"), text="16 tenths divided by 8 is 2 tenths."),
    ],
    answer="9.6 ÷ 8 = 1.2",
    check="Check: 1.2 x 8 = 9.6",
    note_lines=[
        "SAY:",
        "- Your turn in your fluency book. 9 point 6 divided by 8.",
        "- Point up first, then divide the ones, then rename.",
        "",
        "DO:",
        "- 90 seconds. Walk and check the point is lined up before you click.",
        "",
        "CLICK 1 - the point.",
        "CLICK 2 - 9 ones divided by 8 is 1 one, 1 left over.",
        "CLICK 3 - rename 1 one as 10 tenths, so the tenths column holds 16.",
        "CLICK 4 - 16 tenths divided by 8 is 2 tenths.",
        "CLICK 5 - the answer, 1 point 2.",
        "",
        "WATCH FOR:",
        "- Whole-number answers. That means the point was dropped.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="4",
        digits=["6", ".", "4"],
        headers=["O", "", "t"],
        quotient=["1", ".", "6"],
        renames={2: "2"},
        answer="6.4 ÷ 4 = 1.6",
        hints=["Point straight up first.",
               "6 ones divided by 4 is 1 one, 2 ones left over.",
               "Rename 2 ones as 20 tenths, so tenths holds 24."],
    ),
    questions=[
        ("4.8 ÷ 4", "1.2"),
        ("6.9 ÷ 3", "2.3"),
        ("8.4 ÷ 6", "1.4"),
        ("9.5 ÷ 5", "1.9"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- Copy the set-out from the worked example on the left.",
        "",
        "DO:",
        "- 5 to 6 minutes. Circulate and check the point is lined up.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Questions 3 and 4 both need renaming. Students who stop at a remainder",
        "  have not renamed into the tenths column.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        steps = []
        steps.append(capture(sl, lambda: V.frac_bar(
            sl, 2.60, 2.30, 8.00, 0.62, 1, 0, label="1 whole", label_side="left")))
        steps.append(capture(sl, lambda: V.frac_bar(
            sl, 2.60, 3.04, 8.00, 0.62, 2, 1, label="1/2", label_side="left")))
        steps.append(capture(sl, lambda: V.frac_bar(
            sl, 2.60, 3.78, 8.00, 0.62, 4, 1, label="1/4", label_side="left",
            fill=BLUE)))
        steps.append(capture(sl, lambda: (
            V.frac_line(sl, 3.00, 5.35, 7.20, 4,
                        labels={0: "0", 1: "1/4", 2: "1/2", 3: "3/4", 4: "1"},
                        marks=[(1, "1/4", BLUE), (2, "1/2", ORANGE)])["line"],
            V.frac_line(sl, 3.00, 5.35, 7.20, 4, labels={},
                        marks=[(1, "1/4", BLUE), (2, "1/2", ORANGE)])["marks"],
        )))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 2.60, 6.15, 8.00,
            "The bigger the bottom number, the smaller each piece.")))
        return steps

    return built(prs, "Which piece is bigger?", "choral", draw, [
        "SAY:",
        "- Here is one whole. Now I cut it into halves, and here is one half.",
        "- Now the same whole cut into quarters. Here is one quarter.",
        "- Which piece is bigger, the half or the quarter?",
        "- The half, even though 4 is a bigger number than 2.",
        "",
        "DO:",
        "- Point along the two shaded lengths so the difference is obvious.",
        "- Choral response: which is bigger, one half or one quarter?",
        "",
        "CLICK 1 - the whole.",
        "CLICK 2 - halves, with one half shaded.",
        "CLICK 3 - quarters, with one quarter shaded.",
        "CLICK 4 - the same two fractions as points on a number line.",
        "CLICK 5 - the big idea for today.",
        "",
        "WATCH FOR:",
        "- Students who pick the quarter because 4 is bigger. That is exactly the",
        "  idea this lesson fixes.",
    ], prompt="Same whole, cut two different ways. Which piece is bigger?")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_denominator(sl, cx, cy, cw, ch):
    V.frac(sl, cx - 2.00, cy + 0.42, 3, 4, size=40)
    ring = add_shape(sl, MSO_SHAPE.OVAL, cx - 2.10, cy + 1.24, 1.24, 0.82)
    ring.fill.background()
    ring.line.color.rgb = RED
    ring.line.width = 25400
    textbox(sl, cx - 2.15, cy + 2.10, 1.35, 0.32, "the bottom", size=13, bold=True,
            color=RED, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 0.60, cy + 0.95, 2.70, 0.58, 4, 3)
    textbox(sl, cx - 0.60, cy + 1.62, 2.70, 0.60, "4 equal pieces\nin the whole",
            size=14, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_unit(sl, cx, cy, cw, ch):
    V.frac(sl, cx - 2.00, cy + 0.42, 1, 5, size=40)
    ring = add_shape(sl, MSO_SHAPE.OVAL, cx - 2.10, cy + 0.36, 1.24, 0.82)
    ring.fill.background()
    ring.line.color.rgb = RED
    ring.line.width = 25400
    textbox(sl, cx - 2.15, cy + 2.10, 1.35, 0.32, "always 1", size=13, bold=True,
            color=RED, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 0.60, cy + 0.95, 2.70, 0.58, 5, 1, fill=BLUE)
    textbox(sl, cx - 0.60, cy + 1.62, 2.70, 0.60, "one single piece\nof the whole",
            size=14, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words we will use all week.",
    "- The denominator is the bottom number. It names the size of each piece.",
    "- A unit fraction has a 1 on top. It is one single piece of the whole.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Point to the bottom number, then to the bar, so the link is visible.",
]


def vocab_denominator(prs):
    def example(sl, x, y):
        V.frac(sl, x + 0.30, y + 0.10, 3, 4, size=44)
        ring = add_shape(sl, MSO_SHAPE.OVAL, x + 0.18, y + 0.98, 1.36, 0.92)
        ring.fill.background()
        ring.line.color.rgb = RED
        ring.line.width = 25400
        V.frac_bar(sl, x + 2.05, y + 0.60, 2.95, 0.58, 4, 3)
        textbox(sl, x + 2.05, y + 1.32, 2.95, 0.70,
                "The 4 says: cut the whole into 4 equal pieces.", size=15,
                color=CHALK)

    def nonexample(sl, x, y):
        V.frac(sl, x + 0.30, y + 0.10, 3, 4, size=44)
        ring = add_shape(sl, MSO_SHAPE.OVAL, x + 0.18, y + 0.06, 1.36, 0.92)
        ring.fill.background()
        ring.line.color.rgb = RED
        ring.line.width = 25400
        V.frac_bar(sl, x + 2.05, y + 0.60, 2.95, 0.58, 4, 3)
        textbox(sl, x + 2.05, y + 1.32, 2.95, 0.70,
                "The 3 counts pieces. That is the numerator.", size=15, color=CHALK)

    return vocab_card(
        prs, "Denominator",
        "The bottom number of a fraction. It names the size of each piece.",
        ["The 4 names the size:", "quarters."],
        ["The top number counts pieces.", "It does not name the size."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Denominator. Say it with me.",
            "- It is the bottom number, and it names the size of each piece.",
            "- Four on the bottom means the whole was cut into four equal pieces.",
            "- The top number is the numerator. It counts how many pieces we have.",
            "",
            "DO:",
            "- Point to the bottom, then to the bar, then say denominator together.",
            "",
            "WATCH FOR:",
            "- Students who point to the top when you ask for the denominator.",
        ])


def vocab_unit_fraction(prs):
    def example(sl, x, y):
        V.frac(sl, x + 0.30, y + 0.10, 1, 5, size=44)
        V.frac_bar(sl, x + 2.05, y + 0.60, 2.95, 0.58, 5, 1, fill=BLUE)
        textbox(sl, x + 2.05, y + 1.32, 2.95, 0.70,
                "One piece out of five. The top number is 1.", size=15, color=CHALK)

    def nonexample(sl, x, y):
        V.frac(sl, x + 0.30, y + 0.10, 3, 5, size=44)
        V.frac_bar(sl, x + 2.05, y + 0.60, 2.95, 0.58, 5, 3, fill=BLUE)
        textbox(sl, x + 2.05, y + 1.32, 2.95, 0.70,
                "Three pieces, so the top number is not 1.", size=15, color=CHALK)

    return vocab_card(
        prs, "Unit fraction",
        "A fraction with 1 on top. It is one single piece of the whole.",
        ["1/5 is one piece", "out of five equal pieces."],
        ["3/5 is three pieces,", "so it is not a unit fraction."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Unit fraction. Say it with me.",
            "- A unit fraction has a 1 on top, so it is one single piece.",
            "- One half, one third, one fifth are all unit fractions.",
            "",
            "DO:",
            "- Ask for three more unit fractions. Take them as choral responses.",
            "",
            "WATCH FOR:",
            "- Students who offer 2/5. Ask: how many pieces is that?",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.15, "Step 1"),
                textbox(sl, 2.45, 2.22, 3.90, 0.80,
                        "Both are eighths, so every piece is the same size.",
                        size=19, color=BLACK),
                V.frac_bar(sl, 6.90, 2.15, 5.60, 0.60, 8, 3, label="3/8",
                           label_side="bottom"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.10, "Step 2"),
                textbox(sl, 2.45, 3.17, 3.90, 0.80,
                        "5/8 has more of those same-size pieces than 3/8.",
                        size=19, color=BLACK),
                V.frac_bar(sl, 6.90, 3.30, 5.60, 0.60, 8, 5, label="5/8",
                           label_side="bottom", fill=BLUE),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.05, "Step 3"),
                textbox(sl, 2.45, 4.12, 3.90, 0.80,
                        "On the number line, 5/8 sits further along than 3/8.",
                        size=19, color=BLACK),
                V.frac_line(sl, 7.30, 5.30, 5.00, 8,
                            labels={0: "0", 3: "3/8", 5: "5/8", 8: "1"},
                            marks=[(3, "3/8", ORANGE), (5, "5/8", BLUE)])["line"],
                V.frac_line(sl, 7.30, 5.30, 5.00, 8, labels={},
                            marks=[(3, "3/8", ORANGE), (5, "5/8", BLUE)])["marks"],
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.05, 5.30, "5/8  >  3/8", size=28),
                V.rule_banner(sl, 0.95, 5.92, 5.30,
                              "Same bottom? Compare the tops.", size=18),
            )),
        ]

    return built(prs, "Watch me: same bottom number", "teacher", draw, [
        "SAY:",
        "- Watch me compare three eighths and five eighths.",
        "- Both are eighths, so every single piece is exactly the same size.",
        "- That means I only need to count the pieces on top.",
        "- Five pieces is more than three pieces, so five eighths is larger.",
        "",
        "DO:",
        "- Run a finger along each shaded length as it appears.",
        "",
        "CLICK 1 - both are eighths, and the 3/8 bar.",
        "CLICK 2 - the 5/8 bar, longer.",
        "CLICK 3 - the same two fractions on a number line.",
        "CLICK 4 - the answer and the rule.",
        "",
        "MISCONCEPTION:",
        "Some students look at the bottom number even when the bottoms match.",
        "Recast it: same bottom means same-size pieces, so count the top.",
    ], prompt="3/8 and 5/8 are both eighths. Do I need to change anything first?")


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.15, "Step 1"),
                textbox(sl, 2.45, 2.22, 3.90, 0.80,
                        "Start with one whole. Both fractions cut up this same "
                        "whole.", size=19, color=BLACK),
                V.frac_bar(sl, 6.90, 2.15, 5.60, 0.60, 1, 0, label="1 whole",
                           label_side="bottom"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.10, "Step 2"),
                textbox(sl, 2.45, 3.17, 3.90, 0.80,
                        "Cut it into 3. One third is one piece out of three.",
                        size=19, color=BLACK),
                V.frac_bar(sl, 6.90, 3.30, 5.60, 0.60, 3, 1, label="1/3",
                           label_side="bottom"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.05, "Step 3"),
                textbox(sl, 2.45, 4.12, 3.90, 0.80,
                        "Cut the same whole into 6. Each piece is smaller.",
                        size=19, color=BLACK),
                V.frac_bar(sl, 6.90, 4.45, 5.60, 0.60, 6, 1, label="1/6",
                           label_side="bottom", fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.05, 5.30, "1/3  >  1/6", size=28),
                V.rule_banner(sl, 0.95, 5.92, 5.30,
                              "More pieces means a smaller piece.", size=18),
            )),
        ]

    return built(prs, "Watch me: more pieces, smaller piece", "teacher", draw, [
        "SAY:",
        "- Now two unit fractions: one third and one sixth. Both have a 1 on top.",
        "- Same whole. Cut into three, each piece is big.",
        "- Cut that same whole into six, and each piece is half the size.",
        "- So one third is larger than one sixth, even though 6 is bigger than 3.",
        "",
        "DO:",
        "- Point to the two shaded pieces and compare the lengths directly.",
        "",
        "CLICK 1 - the whole.",
        "CLICK 2 - thirds, one piece shaded.",
        "CLICK 3 - sixths, one piece shaded.",
        "CLICK 4 - the answer and the rule.",
        "",
        "MISCONCEPTION:",
        "Students read 6 as more than 3 and choose 1/6. The denominator is not a",
        "count of what you have - it is how many pieces the whole was cut into.",
    ], prompt="1/3 and 1/6 both have 1 on top. Think about the size of one piece.")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.frac_bar(sl, 1.30, 2.30, 5.10, 0.62, 5, 1,
                                           label="1/5", label_side="bottom")),
            capture(sl, lambda: V.frac_bar(sl, 6.90, 2.30, 5.10, 0.62, 8, 1,
                                           label="1/8", label_side="bottom",
                                           fill=BLUE)),
            capture(sl, lambda: (
                textbox(sl, 1.30, 3.95, 4.00, 0.34, "The two pieces side by side:",
                        size=15, bold=True, color=CHALK),
                V.frac_bar(sl, 1.30, 4.35, 1.02, 0.55, 1, 1, label="1/5",
                           label_side="bottom", label_size=14),
                V.frac_bar(sl, 2.70, 4.35, 0.64, 0.55, 1, 1, label="1/8",
                           label_side="bottom", label_size=14, fill=BLUE),
                V.answer_banner(sl, 4.40, 4.35, 6.00, "1/5 is larger", size=28),
                icon(sl, "tick", 11.05, 4.27, 0.72),
            )),
        ]

    return hinge(
        prs,
        "Which is larger, 1/5 or 1/8?",
        "Both are unit fractions. Think about the size of ONE piece.",
        draw,
        "Choosing 1/8 because 8 is bigger than 5",
        "Students read the denominators as ordinary numbers, so 8 looks like more. "
        "The denominator is not a count of pieces you have - it is how many pieces "
        "the whole was cut into. More cuts means smaller pieces. Send them back to "
        "the two bars and compare the shaded lengths, not the numbers.",
        [
            "SAY:",
            "- Whiteboards up. Which is larger, one fifth or one eighth?",
            "- Both are unit fractions, so picture the size of one piece.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - one fifth on the bar.",
            "CLICK 2 - one eighth on the same length.",
            "CLICK 3 - the two pieces side by side, and the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 1/5. Move to the We Do.",
            "PIVOT if a group writes 1/8 - they are comparing 5 and 8 as whole",
            "numbers. Use the optional re-teach slide that follows, then re-check.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.whole_bracket(sl, 2.60, 2.05, 8.00, "the SAME whole every time")
        V.frac_bar(sl, 2.60, 2.50, 8.00, 0.60, 1, 0, label="1 whole",
                   label_side="bottom")
        V.frac_bar(sl, 2.60, 3.50, 8.00, 0.60, 5, 1, label="1/5 - one piece out of 5",
                   label_side="bottom")
        V.frac_bar(sl, 2.60, 4.50, 8.00, 0.60, 8, 1, label="1/8 - one piece out of 8",
                   label_side="bottom", fill=BLUE)
        V.rule_banner(sl, 2.60, 5.60, 8.00, "More cuts, more pieces, smaller pieces.")
        textbox(sl, 0.95, 6.35, 11.40, 0.45,
                "Re-check together: which is larger, 1/3 or 1/10?", size=21,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Cut the same whole two ways",
                   "Same whole. Cut it 5 ways, then 8 ways. Watch the pieces shrink.",
                   draw, [
                       "SAY:",
                       "- Let us cut the same whole twice and look at one piece each time.",
                       "- Five cuts gives five pieces. Here is one of them.",
                       "- Eight cuts gives eight pieces, and each one is smaller.",
                       "- So one fifth is the larger piece.",
                       "",
                       "DO:",
                       "- Point to the two shaded pieces. Ask which is longer.",
                       "- Re-check with 1/3 and 1/10 before moving on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 3.90, 0.80,
                        "They are all sixths, so every piece is the same size.",
                        size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.20, "Step 2"),
                textbox(sl, 2.45, 3.27, 3.90, 0.80,
                        "Compare the top numbers: 1, 3 and 4.", size=19,
                        color=BLACK),
                V.frac_bar(sl, 6.90, 2.15, 5.60, 0.58, 6, 1, label="1/6",
                           label_side="bottom"),
                V.frac_bar(sl, 6.90, 3.28, 5.60, 0.58, 6, 3, label="3/6",
                           label_side="bottom"),
                V.frac_bar(sl, 6.90, 4.41, 5.60, 0.58, 6, 4, label="4/6",
                           label_side="bottom"),
            )),
            capture(sl, lambda: V.answer_banner(
                sl, 0.95, 4.65, 5.30, "1/6  <  3/6  <  4/6", size=28)),
        ]

    return built(prs, "Together: order 3/6, 1/6 and 4/6", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. Put three sixths, one sixth and four sixths in order,",
        "  smallest first.",
        "- Talk it through with your partner before you write.",
        "",
        "DO:",
        "- 90 seconds with a partner, then take one answer from the room.",
        "",
        "CLICK 1 - they are all sixths, so the pieces match.",
        "CLICK 2 - compare the tops, and the three bars.",
        "CLICK 3 - the order, smallest first.",
        "",
        "WATCH FOR:",
        "- Pairs who write the fractions in the order they were given. Ask them to",
        "  point to the shortest bar first.",
    ], prompt="With your partner: same bottom number, so just compare the tops.",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.frac_bar(sl, 4.00, 2.15, 6.60, 0.62, 2, 1, label="1/2",
                           label_side="left"),
                V.frac_bar(sl, 4.00, 2.95, 6.60, 0.62, 4, 1, label="1/4",
                           label_side="left"),
                V.frac_bar(sl, 4.00, 3.75, 6.60, 0.62, 8, 1, label="1/8",
                           label_side="left", fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 2.20, 4.50, 8.90, "1/8  <  1/4  <  1/2",
                                size=30),
                textbox(sl, 2.20, 5.16, 8.90, 0.34,
                        "The bottom numbers go 8, 4, 2 - backwards!", size=18,
                        bold=True, color=RED, align=PP_ALIGN.CENTER),
                icon(sl, "tick", 11.35, 4.44, 0.72),
            )),
        ]

    return hinge(
        prs,
        "Order these smallest first: 1/2, 1/4, 1/8",
        "All unit fractions. Think about the size of ONE piece.",
        draw,
        "Writing 1/2, 1/4, 1/8 because 2, 4, 8 looks in order",
        "The list of denominators already looks ordered, so students copy it "
        "straight down. But the denominator counts the cuts, so as it grows the "
        "piece shrinks. Line the three bars up again and read the shaded lengths "
        "instead of the numbers.",
        [
            "SAY:",
            "- Whiteboards. Put one half, one quarter and one eighth in order,",
            "  smallest first.",
            "- Each one has a 1 on top, so think about the size of one piece.",
            "",
            "DO:",
            "- 60 seconds. Show me on three, two, one. Scan before you click.",
            "",
            "CLICK 1 - the three bars, same whole each time.",
            "CLICK 2 - the order, and the pattern in the bottom numbers.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 1/8, 1/4, 1/2.",
            "PIVOT if the room writes 1/2, 1/4, 1/8 - use the optional re-teach",
            "slide that follows, then re-check with 1/3 and 1/12.",
        ])


def reteach_2(prs):
    def draw(sl):
        rows = [(2, 1, "1/2"), (3, 1, "1/3"), (4, 1, "1/4"), (6, 1, "1/6"),
                (8, 1, "1/8")]
        V.frac_wall(sl, 3.40, 2.20, 7.40, rows, row_h=0.52, gap=0.14,
                    label_side="left")
        V.rule_banner(sl, 0.95, 5.60, 11.40,
                      "As the bottom number grows, the shaded piece shrinks.")
        textbox(sl, 0.95, 6.35, 11.40, 0.45,
                "Re-check together: which is smaller, 1/6 or 1/12?", size=21,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Bottom numbers run backwards",
                   "Read the bottom numbers down the page, then read the bars.",
                   draw, [
                       "SAY:",
                       "- Read the bottom numbers down the page: two, three, four, six, eight.",
                       "- Now read the shaded pieces. They get smaller every time.",
                       "- For unit fractions, a bigger bottom number means a smaller fraction.",
                       "",
                       "DO:",
                       "- Trace down the shaded column with a finger.",
                       "- Re-check with 1/6 and 1/12.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.42, "Which is larger: 3/8 or 5/8?", size=20,
            bold=True, color=BLACK)
    textbox(sl, x + 0.25, y + 0.46, 4.45, 0.36,
            "Same bottom number, so compare the tops.", size=15, color=RED)
    V.frac_bar(sl, x + 0.35, y + 0.98, 4.20, 0.50, 8, 3, label="3/8",
               label_side="bottom", label_size=15)
    V.frac_bar(sl, x + 0.35, y + 1.98, 4.20, 0.50, 8, 5, label="5/8",
               label_side="bottom", label_size=15, fill=BLUE)
    V.answer_banner(sl, x + 0.25, y + 2.95, 4.45, "5/8  >  3/8", size=24, h=0.62)


YOU_DO = dict(
    you_do_title="Your turn: comparing and ordering fractions",
    you_do_steps=["First: read both fractions.",
                  "Next: draw or picture the bars.",
                  "Then: compare or order, and explain."],
    you_do_columns=[
        ("mild", "Mild", ["3/8 or 5/8", "2/6 or 5/6", "1/3 or 1/6"],
         "Enabling Scaffold - the bars are drawn for you."),
        ("warm", "Warm", ["4/9 or 7/9", "1/4 or 1/9", "Order 2/5, 4/5, 1/5"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Order 1/2, 1/6, 1/3", "Is 1/7 > 1/4?", "Explain your rule"],
         "Extension - ordering and justifying."),
    ],
    you_do_callout="Same bottom? Compare the tops!",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Copy the set-out from the worked example on the left.",
        "- Every comparison needs a reason, not just a circle.",
        "",
        "DO:",
        "- Hand out the sheets. Circulate and listen for the two rules.",
        "- Cold call two students to explain one comparison each.",
        "",
        "WATCH FOR:",
        "- Students ordering unit fractions by the bottom number. Send them back",
        "  to the bars.",
    ],
)


SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Fractions: Comparing and Ordering Fractions",
    header_notes=[
        "SAY:",
        "- This week is all about fractions. Today we compare them and order them.",
        "- Our two tools are the fraction wall and the number line.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 1 of 4. Some of you may remember fractions from earlier",
        "years; if this feels new, that is okay - we build it together today.",
    ],
    review_focus="The Four Operations",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. The four operations, not today's fractions.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk and low stakes.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Halves and Quarters",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard and the printed fraction wall.",
        "",
        "DO:",
        "- Hand out the fraction wall before you start.",
    ],
    launch=launch,
    intention="We are learning to compare and order fractions using the fraction "
              "wall and the number line.",
    criteria=["I can compare two fractions that have the same bottom number.",
              "I can compare unit fractions (a top number of 1).",
              "I can put a set of fractions in order and explain why."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone. The second is today's",
        "threshold. The third asks for reasoning.",
    ],
    word_a="Denominator",
    word_b="Unit fraction",
    mini_a=mini_denominator,
    mini_b=mini_unit,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_denominator,
    vocab_b=vocab_unit_fraction,
    explore_title="Comparing and Ordering Fractions",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Show how you know - a picture "
                "counts.",
    exit_questions=("Which is larger, 3/5 or 4/5?", "Which is larger, 1/4 or 1/7?"),
    exit_blanks=["Larger: ____", "How I know: ____"],
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two comparisons. Each one needs a reason.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 4/5 is larger (same bottom, more pieces). 1/4 is larger (fewer",
        "pieces means a bigger piece).",
        "",
        "WATCH FOR:",
        "- Students who write 1/7. Revisit unit fractions at the start of Session 2.",
    ],
    reflect_criteria=["I can compare two fractions that have the same bottom number.",
                      "I can compare unit fractions (a top number of 1).",
                      "I can put a set of fractions in order and explain why."],
    reflect_question="Turn and talk: why does a bigger bottom number give a smaller "
                     "unit fraction?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why a bigger bottom number gives a",
        "  smaller unit fraction.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
    ],
    **YOU_DO
)
