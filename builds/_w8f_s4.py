"""Week 8, Session 4 - Real-World Fraction Problems (Year 6)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, step_chip, textbox,
    vocab_card,
)
import _frac_vis as V
from _w8f_common import built, hinge, reteach
from _w8f_s3 import solve_by_renaming

SESSION = 4


# ======================================================================================
# Daily Review - fractions, decimals and measurement
# ======================================================================================

def dr_model(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.frac_bar(sl, 2.60, 2.45, 8.00, 0.70, 10, 7,
                                           label="7 parts out of 10 are shaded",
                                           label_side="bottom")),
            capture(sl, lambda: textbox(
                sl, 2.60, 3.55, 8.00, 0.50,
                "Each part is one tenth, and we have 7 of them.", size=24,
                color=BLACK, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: (
                textbox(sl, 4.20, 4.30, 2.20, 0.55, "O  .  t", size=24, bold=True,
                        color=BLUE, align=PP_ALIGN.CENTER),
                textbox(sl, 4.20, 4.85, 2.20, 0.60, "0  .  7", size=34, bold=True,
                        color=BLACK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: V.answer_banner(sl, 6.90, 4.70, 4.60,
                                                "7/10 = 0.7", size=30)),
        ]

    return built(prs, "Daily Review: write 7/10 as a decimal", "teacher", draw, [
        "SAY:",
        "- Daily Review. Fractions, decimals and measurement.",
        "- Seven tenths means seven parts out of ten equal parts.",
        "",
        "DO:",
        "- Point to the tenths column as you say the word tenths.",
        "",
        "CLICK 1 - the bar with 7 of the 10 parts shaded.",
        "CLICK 2 - name the part: each one is a tenth.",
        "CLICK 3 - the place-value columns.",
        "CLICK 4 - the answer, 0 point 7.",
    ], prompt="Tenths sit in the first column after the decimal point.")


def dr_turn_a(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                textbox(sl, 1.30, 2.35, 5.20, 0.55, "1 m  =  100 cm", size=30,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER),
                textbox(sl, 1.30, 3.00, 5.20, 0.44, "so metres to centimetres is "
                                                    "x 100", size=19, color=RED,
                        align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: textbox(
                sl, 1.30, 3.80, 5.20, 0.60, "2.5  x  100", size=30, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: (
                textbox(sl, 7.10, 2.45, 5.20, 0.44, "2 whole metres = 200 cm",
                        size=22, color=BLACK),
                textbox(sl, 7.10, 3.15, 5.20, 0.44, "half a metre = 50 cm", size=22,
                        color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(sl, 7.10, 4.10, 5.20,
                                                "2.5 m = 250 cm", size=28)),
        ]

    return built(prs, "Your turn: 2.5 m = ____ cm", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Change 2 point 5 metres into centimetres.",
        "- One metre is 100 centimetres, so we are going DOWN a unit and the",
        "  number gets bigger.",
        "",
        "DO:",
        "- 60 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the conversion fact.",
        "CLICK 2 - the calculation.",
        "CLICK 3 - split it: 2 metres and half a metre.",
        "CLICK 4 - the answer, 250 centimetres.",
        "",
        "WATCH FOR:",
        "- Answers of 25 cm. That is dividing instead of multiplying.",
    ], prompt="1 metre = 100 centimetres. Which way does the number go?")


def dr_turn_b(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                textbox(sl, 4.20, 2.35, 4.60, 0.50, "O  .  t   h", size=24,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER),
                textbox(sl, 4.20, 2.90, 4.60, 0.46, "0  .  3   0", size=28,
                        bold=True, color=BLACK, align=PP_ALIGN.CENTER),
                textbox(sl, 4.20, 3.40, 4.60, 0.46, "0  .  0   3", size=28,
                        bold=True, color=BLACK, align=PP_ALIGN.CENTER),
                textbox(sl, 4.20, 3.90, 4.60, 0.46, "0  .  3   3", size=28,
                        bold=True, color=BLACK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: textbox(
                sl, 1.20, 4.55, 11.00, 0.44,
                "Line the columns up, then read the tenths column first.", size=21,
                color=BLACK, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: V.answer_banner(
                sl, 2.60, 5.20, 8.00, "0.03  <  0.3  <  0.33", size=30)),
        ]

    return built(prs, "Your turn: order 0.3, 0.03 and 0.33", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Put 0 point 3, 0 point 0 3 and 0 point 3 3 in order,",
        "  smallest first.",
        "- Write them under each other with the points lined up.",
        "",
        "DO:",
        "- 60 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the three numbers in place-value columns.",
        "CLICK 2 - read the tenths column first.",
        "CLICK 3 - the order.",
        "",
        "WATCH FOR:",
        "- Students who read 0.03 as the largest because 03 looks like 3.",
    ], prompt="Write them under each other with the points lined up.")


# ======================================================================================
# Number Fluency - decimal division
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 9.0 ÷ 4",
    icon_name="teacher",
    divisor="4",
    digits=["9", ".", "0", "0"],
    headers=["O", "", "t", "h"],
    quotient=["2", ".", "2", "5"],
    steps=[
        dict(q=(1, "."),
             text="Point straight up first. I have written two zeros after it so "
                  "there is somewhere to keep renaming."),
        dict(q=(0, "2"),
             text="9 ones divided by 4 is 2 ones. There is 1 one left over."),
        dict(rn=(2, "1"), flag="1 one becomes 10 tenths",
             text="Rename the 1 one as 10 tenths."),
        dict(q=(2, "2"), rn=(3, "2"), flag="2 tenths become 20 hundredths",
             text="10 tenths divided by 4 is 2 tenths, with 2 tenths left. Rename "
                  "those as 20 hundredths."),
        dict(q=(3, "5"), text="20 hundredths divided by 4 is 5 hundredths."),
    ],
    answer="9.0 ÷ 4 = 2.25",
    check="Check: 2.25 x 4 = 9",
    note_lines=[
        "SAY:",
        "- Watch me. 9 point 0 divided by 4.",
        "- This one does not finish in the tenths column, so I keep renaming into",
        "  hundredths. Writing zeros after the point does not change the number.",
        "",
        "CLICK 1 - the point, and the extra zeros.",
        "CLICK 2 - 9 ones divided by 4 is 2 ones, 1 one left.",
        "CLICK 3 - rename 1 one as 10 tenths.",
        "CLICK 4 - 2 tenths, with 2 tenths left, renamed as 20 hundredths.",
        "CLICK 5 - 20 hundredths divided by 4 is 5 hundredths.",
        "CLICK 6 - the answer, 2 point 2 5.",
        "",
        "TEACHER NOTES:",
        "9, 9.0 and 9.00 are the same number. The zeros just make room to rename.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 9.6 ÷ 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["9", ".", "6"],
    headers=["O", "", "t"],
    quotient=["2", ".", "4"],
    steps=[
        dict(q=(1, "."), text="Point straight up first."),
        dict(q=(0, "2"),
             text="9 ones divided by 4 is 2 ones. There is 1 one left over."),
        dict(rn=(2, "1"), flag="1 one becomes 10 tenths",
             text="Rename the 1 one as 10 tenths. 10 and 6 is 16 tenths."),
        dict(q=(2, "4"), text="16 tenths divided by 4 is 4 tenths."),
    ],
    answer="9.6 ÷ 4 = 2.4",
    check="Check: 2.4 x 4 = 9.6",
    note_lines=[
        "SAY:",
        "- Your turn in your fluency book. 9 point 6 divided by 4.",
        "- This one does finish in the tenths column.",
        "",
        "DO:",
        "- 90 seconds. Walk and check the point is lined up.",
        "",
        "CLICK 1 - the point.",
        "CLICK 2 - 9 ones divided by 4 is 2 ones, 1 left over.",
        "CLICK 3 - rename 1 one as 10 tenths, so tenths holds 16.",
        "CLICK 4 - 16 tenths divided by 4 is 4 tenths.",
        "CLICK 5 - the answer, 2 point 4.",
        "",
        "WATCH FOR:",
        "- Students who keep going into hundredths when there is nothing left.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="5",
        digits=["8", ".", "5"],
        headers=["O", "", "t"],
        quotient=["1", ".", "7"],
        renames={2: "3"},
        answer="8.5 ÷ 5 = 1.7",
        hints=["Point straight up, then divide the ones.",
               "8 ones divided by 5 is 1 one, 3 ones left over.",
               "Rename 3 ones as 30 tenths, so tenths holds 35."],
    ),
    questions=[
        ("8.8 ÷ 8", "1.1"),
        ("6.5 ÷ 5", "1.3"),
        ("12.6 ÷ 6", "2.1"),
        ("9.0 ÷ 5", "1.8"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- Number 3 starts in the tens column. Number 4 needs a zero after the point.",
        "",
        "DO:",
        "- 5 to 6 minutes. Circulate.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Students who stop at a remainder instead of renaming into tenths.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.frac_bar(sl, 3.20, 2.30, 7.60, 0.56, 2, 1,
                                           label="1/2 cup flour",
                                           label_side="left", label_size=15)),
            capture(sl, lambda: V.frac_bar(sl, 3.20, 3.06, 7.60, 0.56, 4, 1,
                                           label="1/4 cup oats", label_side="left",
                                           label_size=15, fill=BLUE)),
            capture(sl, lambda: textbox(
                sl, 3.20, 3.80, 7.60, 0.42,
                "Different sized parts, so we cannot add them yet.", size=21,
                bold=True, color=RED, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: V.frac_bar(sl, 3.20, 4.34, 7.60, 0.56, 4, 3,
                                           label="2/4 + 1/4 = 3/4",
                                           label_side="left", label_size=15)),
            capture(sl, lambda: V.rule_banner(
                sl, 2.60, 5.30, 8.80,
                "Match the parts, add the tops, then write the unit: 3/4 of a cup.")),
        ]

    return built(prs, "A recipe needs 1/2 cup and 1/4 cup", "choral", draw, [
        "SAY:",
        "- A recipe needs half a cup of flour and a quarter cup of oats.",
        "- How much dry mix is there altogether?",
        "- The half and the quarter are different sizes, so we match them first.",
        "- Half a cup is the same as two quarter cups. Two quarters and one",
        "  quarter is three quarters.",
        "",
        "DO:",
        "- Hold up a measuring cup if you have one.",
        "- Choral response: how many quarter cups make a half cup?",
        "",
        "CLICK 1 - half a cup.",
        "CLICK 2 - a quarter cup.",
        "CLICK 3 - the problem: different sized parts.",
        "CLICK 4 - matched into quarters and added.",
        "CLICK 5 - the rule, including the unit.",
        "",
        "WATCH FOR:",
        "- Answers with no unit. Three quarters of what?",
    ], prompt="How much dry mix is there altogether?")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_lcd(sl, cx, cy, cw, ch):
    V.frac_bar(sl, cx - 2.05, cy + 0.40, 4.05, 0.52, 6, 3)
    textbox(sl, cx - 2.05, cy + 1.00, 4.05, 0.32, "1/2 = 3/6", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 2.05, cy + 1.38, 4.05, 0.52, 6, 2, fill=BLUE)
    textbox(sl, cx - 2.05, cy + 1.98, 4.05, 0.32, "1/3 = 2/6 - sixths is lowest",
            size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_simplify(sl, cx, cy, cw, ch):
    V.frac_bar(sl, cx - 2.05, cy + 0.40, 4.05, 0.52, 8, 6)
    textbox(sl, cx - 2.05, cy + 1.00, 4.05, 0.32, "6/8", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 2.05, cy + 1.38, 4.05, 0.52, 4, 3, fill=BLUE)
    textbox(sl, cx - 2.05, cy + 1.98, 4.05, 0.32, "3/4 - same amount, fewer pieces",
            size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words for today.",
    "- The lowest common denominator is the smallest bottom number both fractions",
    "  can rename into.",
    "- Simplify means write the answer with the smallest numbers that name the",
    "  same amount.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Point to the matching shaded lengths on each pair of bars.",
]


def vocab_lcd(prs):
    def example(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 6, 3, label="1/2 = 3/6",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 6, 2, label="1/3 = 2/6",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "6 is the smallest bottom that fits both.", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 12, 6, label="1/2 = 6/12",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 12, 4, label="1/3 = 4/12",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "12 works, but it is not the lowest.", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Lowest common denominator",
        "The smallest bottom number that both fractions can rename into.",
        ["Halves and thirds both fit", "into sixths."],
        ["Twelfths work too, but the", "numbers get bigger than they need to be."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Lowest common denominator. Say it with me.",
            "- It is the smallest bottom number both fractions can rename into.",
            "- Halves and thirds both fit into sixths, so six is the lowest.",
            "- Twelve works as well, but the numbers get bigger for no reason.",
            "",
            "DO:",
            "- Ask for the lowest common bottom for 4 and 6. Take 12.",
            "",
            "WATCH FOR:",
            "- Students who always multiply the bottoms. It works, but check",
            "  whether a smaller one would do.",
        ])


def vocab_simplify(prs):
    def example(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 8, 6, label="6/8",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 4, 3, label="3/4",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "Same shaded length, smaller numbers.", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 8, 6, label="6/8",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 7, 5, label="5/7",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "Smaller numbers, but a different amount.", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Simplify",
        "Write the answer with the smallest numbers that name the same amount.",
        ["6/8 and 3/4 shade the", "same length. 3/4 is simpler."],
        ["5/7 has smaller numbers,", "but it is not the same amount."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Simplify. Say it with me.",
            "- Simplify means write the same amount using smaller numbers.",
            "- Six eighths and three quarters shade exactly the same length, so",
            "  three quarters is the simpler name.",
            "- Taking one off the top and one off the bottom is not simplifying.",
            "  That changes the amount.",
            "",
            "DO:",
            "- Ask for a simpler name for 4/8. Take 1/2.",
            "",
            "WATCH FOR:",
            "- Students who subtract instead of dividing top and bottom.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    return solve_by_renaming(
        prs, "Recipe: 1/2 cup + 1/4 cup",
        "Half a cup of flour, a quarter cup of oats. How much altogether?",
        ["Find the fractions: 1/2 and 1/4. Altogether means add.",
         "4 is a multiple of 2, so rename 1/2 into quarters.",
         "Add the tops, then write the unit: cups."],
        (1, 2, 2, 4, "x 2"),
        [(2, 4), "+", (1, 4), "=", (3, 4)],
        (4, 3, "3/4 of a cup"),
        "3/4 of a cup",
        "Always finish with the unit.",
        [
            "SAY:",
            "- A recipe needs half a cup of flour and a quarter cup of oats.",
            "- First I find the fractions: one half and one quarter.",
            "- Altogether tells me to add.",
            "- Four is a multiple of two, so one half becomes two quarters.",
            "- Two quarters plus one quarter is three quarters.",
            "- Three quarters of a CUP. The unit matters in a word problem.",
            "",
            "DO:",
            "- Underline the word altogether on the board as you name the",
            "  operation.",
            "",
            "CLICK 1 - the fractions and the operation.",
            "CLICK 2 - the renaming into quarters.",
            "CLICK 3 - the answer on the bar.",
            "CLICK 4 - the answer with its unit.",
            "",
            "MISCONCEPTION:",
            "An answer of 2/6 comes from adding tops and bottoms. Point at the bar:",
            "2/6 is less than the half cup we started with.",
        ])


def i_do_2(prs):
    return solve_by_renaming(
        prs, "Jug: 5/6 L take away 1/3 L",
        "A jug holds 5/6 L. You pour out 1/3 L. How much is left?",
        ["Find the fractions: 5/6 and 1/3. How much is left means subtract.",
         "6 is a multiple of 3, so rename 1/3 into sixths.",
         "Subtract the tops, then simplify and write the unit."],
        (1, 3, 2, 6, "x 2"),
        [(5, 6), "-", (2, 6), "=", (3, 6)],
        (6, 3, "3/6, which is 1/2"),
        "1/2 of a litre",
        "3/6 simplifies to 1/2.",
        [
            "SAY:",
            "- A jug holds five sixths of a litre. You pour out one third of a litre.",
            "- The fractions are five sixths and one third.",
            "- How much is left tells me to subtract.",
            "- Six is a multiple of three, so one third becomes two sixths.",
            "- Five sixths take away two sixths is three sixths.",
            "- Three sixths is half the jug, so I write one half of a litre.",
            "",
            "DO:",
            "- Underline the words how much is left as you name the operation.",
            "",
            "CLICK 1 - the fractions and the operation.",
            "CLICK 2 - the renaming into sixths.",
            "CLICK 3 - the answer on the bar.",
            "CLICK 4 - the simplified answer with its unit.",
            "",
            "MISCONCEPTION:",
            "Students who leave the answer as 3/6 are not wrong, but push for the",
            "simplest name.",
        ])


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                textbox(sl, 1.20, 2.12, 4.60, 0.34,
                        "Pour IN means add. Rename 2/3 first.", size=17, bold=True,
                        color=RED, align=PP_ALIGN.CENTER),
                V.rename_pair(sl, 1.90, 3.15, 2, 3, 4, 6, "x 2", size=30),
            )),
            capture(sl, lambda: (
                V.frac_row(sl, 6.60, 2.20, [(4, 6), "+", (1, 6), "=", (5, 6)],
                           size=26)[0],
                V.frac_bar(sl, 6.20, 3.50, 5.80, 0.52, 6, 5, label="5/6",
                           label_side="bottom", label_size=15, fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.20, 4.45, 5.10, "5/6 of a litre", size=28,
                                h=0.68),
                icon(sl, "tick", 11.55, 4.42, 0.66),
            )),
        ]

    return hinge(
        prs,
        "Jug: 2/3 L, then pour in 1/6 L",
        "How much is in the jug now? Choose the operation, then rename.",
        draw,
        "Answering 3/9 by adding the tops and the bottoms",
        "2 + 1 = 3 and 3 + 6 = 9 looks tidy, and word problems make students rush "
        "to a number. But 3/9 is only a third of the jug - less than the 2/3 it "
        "held before anything was poured in. Ask the checking question every time: "
        "we added, so should the answer be bigger or smaller?",
        [
            "SAY:",
            "- Whiteboards. A jug has two thirds of a litre and you pour in one",
            "  sixth of a litre. How much is in it now?",
            "- Find the fractions first, then decide add or subtract.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan before you click.",
            "",
            "CLICK 1 - the operation and the renaming.",
            "CLICK 2 - the sum and the bar.",
            "CLICK 3 - the answer with its unit.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 5/6 of a litre.",
            "PIVOT if answers have no unit or the bottoms were added - use the",
            "optional re-teach slide that follows, then re-check.",
        ])


def reteach_1(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.15, 11.40, 0.40,
                "A jug has 2/3 L. You pour in 1/6 L. How much now?", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        for index, (label, colour) in enumerate((("1.  What are the fractions?", RED),
                                                ("2.  Add or subtract?", RED),
                                                ("3.  Can I rename?", RED),
                                                ("4.  What is the unit?", RED))):
            textbox(sl, 1.10, 2.75 + index * 0.55, 4.60, 0.42, label, size=19,
                    bold=True, color=colour)
        for index, answer in enumerate(("2/3 and 1/6", "pour IN, so add",
                                        "6 is a multiple of 3, so 2/3 = 4/6",
                                        "litres")):
            textbox(sl, 5.90, 2.75 + index * 0.55, 6.40, 0.42, answer, size=19,
                    color=BLACK)
        V.frac_bar(sl, 3.20, 5.05, 7.60, 0.52, 6, 5, label="4/6 + 1/6 = 5/6",
                   label_side="left", label_size=15, fill=BLUE)
        V.rule_banner(sl, 2.60, 5.85, 8.80, "Answer: 5/6 of a litre.")
        textbox(sl, 0.95, 6.55, 11.40, 0.40,
                "Re-check together: a bottle has 3/4 L and you drink 1/4 L.",
                size=20, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Four questions every time",
                   "Work through the same four questions every time.", draw, [
                       "SAY:",
                       "- Every fraction word problem answers the same four questions.",
                       "- What are the fractions? Two thirds and one sixth.",
                       "- Add or subtract? Pour in means add.",
                       "- Can I rename? Six is a multiple of three, so two thirds is",
                       "  four sixths.",
                       "- What is the unit? Litres.",
                       "",
                       "DO:",
                       "- Ask the four questions out loud and take answers before revealing.",
                       "- Re-check with the bottle problem at the bottom.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return solve_by_renaming(
        prs, "Muesli: 3/4 cup + 1/8 cup",
        "With your partner: find the fractions, then rename.",
        ["The fractions are 3/4 and 1/8. Altogether means add.",
         "8 is a multiple of 4, so rename 3/4 into eighths.",
         "Add the tops, then write the unit."],
        (3, 4, 6, 8, "x 2"),
        [(6, 8), "+", (1, 8), "=", (7, 8)],
        (8, 7, "7/8 of a cup"),
        "7/8 of a cup",
        "Finish with the unit every time.",
        [
            "SAY:",
            "- Your turn with me. Three quarters of a cup of oats and one eighth of",
            "  a cup of seeds. How much altogether?",
            "- Talk with your partner: which fraction needs renaming?",
            "",
            "DO:",
            "- 2 minutes with a partner. Take an answer before you click.",
            "",
            "CLICK 1 - the fractions and the operation.",
            "CLICK 2 - the renaming into eighths.",
            "CLICK 3 - the answer on the bar.",
            "CLICK 4 - the answer with its unit.",
            "",
            "WATCH FOR:",
            "- Pairs who answer 4/12 by adding tops and bottoms.",
        ],
        icon_name="whiteboard", extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                textbox(sl, 1.20, 2.12, 4.60, 0.34,
                        "Take away means subtract. Rename 1/2.", size=17, bold=True,
                        color=RED, align=PP_ALIGN.CENTER),
                V.rename_pair(sl, 1.90, 3.15, 1, 2, 4, 8, "x 4", size=30),
            )),
            capture(sl, lambda: (
                V.frac_row(sl, 6.60, 2.20, [(7, 8), "-", (4, 8), "=", (3, 8)],
                           size=26)[0],
                V.frac_bar(sl, 6.20, 3.50, 5.80, 0.52, 8, 3, label="3/8",
                           label_side="bottom", label_size=15, fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.20, 4.45, 5.10, "3/8 of a cup", size=28,
                                h=0.68),
                icon(sl, "tick", 11.55, 4.42, 0.66),
            )),
        ]

    return hinge(
        prs,
        "Flour: 7/8 cup, take away 1/2 cup",
        "How much is left? Choose the operation, then rename.",
        draw,
        "Answering 6/6 by subtracting the tops and the bottoms",
        "7 - 1 = 6 and 8 - 2 = 6 gives 6/6, a whole cup - more than the 7/8 cup "
        "we started with, even though we took some away. The bottom number is the "
        "size of the parts, not a quantity to subtract. Rename 1/2 into eighths so "
        "both fractions are made of the same-size parts, then take the tops away.",
        [
            "SAY:",
            "- Whiteboards. Seven eighths of a cup of flour, and you use half a cup.",
            "- How much is left?",
            "",
            "DO:",
            "- 90 seconds. Show me on three, two, one.",
            "",
            "CLICK 1 - the operation and the renaming.",
            "CLICK 2 - the subtraction and the bar.",
            "CLICK 3 - the answer with its unit.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 3/8 of a cup.",
            "PIVOT if answers are bigger than 7/8 - use the optional re-teach slide",
            "that follows, then re-check.",
        ])


def reteach_2(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.15, 11.40, 0.40,
                "Before you write the answer, ask: does that make sense?", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.frac_bar(sl, 3.20, 2.80, 7.60, 0.54, 8, 7, label="we started with 7/8",
                   label_side="left", label_size=15)
        textbox(sl, 3.20, 3.48, 7.60, 0.38, "We TOOK AWAY half a cup.", size=20,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        V.frac_bar(sl, 3.20, 3.98, 7.60, 0.54, 8, 3, label="3/8 is less. Sensible.",
                   label_side="left", label_size=15, fill=BLUE)
        V.frac_bar(sl, 3.20, 4.78, 7.60, 0.54, 6, 6, label="6/6 is MORE. Not sensible.",
                   label_side="left", label_size=15, fill=RED)
        V.rule_banner(sl, 2.60, 5.60, 8.80,
                      "Take away, so the answer must be smaller than what you started "
                      "with.")
        textbox(sl, 0.95, 6.40, 11.40, 0.40,
                "Re-check together: 5/6 of a litre take away 1/3 of a litre.",
                size=20, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Does the answer make sense?",
                   "Estimate before you write, then check the size of your answer.",
                   draw, [
                       "SAY:",
                       "- Before you write an answer, picture the size of it.",
                       "- We started with seven eighths of a cup and took some away.",
                       "- Three eighths is less than seven eighths. That makes sense.",
                       "- Six sixths is a whole cup. That is MORE than we started with,",
                       "  so it cannot be right.",
                       "",
                       "DO:",
                       "- Point at the three bars in order.",
                       "- Re-check with the litre problem at the bottom.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    """Fits the 4.45in x 3.75in space inside the You Do worked-example panel."""
    rename = [(1, 2), "=", (2, 4)]
    total = [(2, 4), "+", (1, 4), "=", (3, 4)]
    textbox(sl, x + 0.25, y, 4.45, 0.34, "1/2 cup + 1/4 cup", size=18, bold=True,
            color=BLACK)
    textbox(sl, x + 0.25, y + 0.36, 4.45, 0.28,
            "Altogether means add. Rename 1/2 into quarters.", size=13, color=RED)
    V.frac_row(sl, x + 0.25 + (4.45 - V.frac_row_w(rename, size=20)) / 2.0, y + 0.68,
               rename, size=20)
    V.frac_row(sl, x + 0.25 + (4.45 - V.frac_row_w(total, size=20)) / 2.0, y + 1.66,
               total, size=20)
    V.frac_bar(sl, x + 0.35, y + 2.66, 4.20, 0.40, 4, 3, fill=BLUE)
    V.answer_banner(sl, x + 0.25, y + 3.14, 4.45, "= 3/4 of a cup", size=22, h=0.44)


SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Fractions: Real-World Fraction Problems",
    header_notes=[
        "SAY:",
        "- Last session this week. Today the fractions arrive inside word problems.",
        "- Same moves as yesterday: find the fractions, rename, then add or",
        "  subtract.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 4 of 4. The extra step today is choosing the operation and",
        "finishing with the unit.",
    ],
    review_focus="Fractions, Decimals & Measurement",
    review_divider_notes=[
        "SAY:",
        "- Daily Review. Fractions, decimals and measurement. Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "The measurement conversion keeps the metric units ticking over.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Cups and Parts",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- A set of measuring cups on the desk makes this one land.",
    ],
    launch=launch,
    intention="We are learning to solve real-world problems by adding and "
              "subtracting fractions.",
    criteria=["I can find the fractions in a word problem.",
              "I can rename fractions so I can add or subtract them.",
              "I can solve a problem and check that my answer makes sense."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "Criterion 3 is the one to push today: does the answer make sense?",
    ],
    word_a="Lowest common denominator",
    word_b="Simplify",
    mini_a=mini_lcd,
    mini_b=mini_simplify,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_lcd,
    vocab_b=vocab_simplify,
    explore_title="Solving Fraction Word Problems",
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
    you_do_title="Your turn: fraction word problems",
    you_do_steps=["First: find the fractions.",
                  "Next: choose add or subtract, then rename.",
                  "Then: solve, simplify and write the unit."],
    you_do_columns=[
        ("mild", "Mild", ["1/2 cup + 1/4 cup", "3/4 L - 1/4 L", "1/3 + 1/6 of a cup"],
         "Enabling Scaffold - the bars are drawn for you."),
        ("warm", "Warm", ["3/4 cup + 1/8 cup", "7/8 L - 1/2 L", "2/3 + 1/6 of a jug"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["5/6 L - 1/2 L, then add 1/4 L", "1/2 + 2/5 of a cup",
                            "Explain your check"],
         "Extension - two-step problems and reasoning."),
    ],
    you_do_callout="Find the fractions, rename, then write the unit!",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Copy the set-out from the worked example on the left.",
        "- Every answer needs a unit: cups or litres.",
        "",
        "DO:",
        "- Hand out the sheets. Circulate and ask: does that answer make sense?",
        "",
        "WATCH FOR:",
        "- Bare numbers with no unit, and answers bigger than what was started with",
        "  on a subtraction.",
    ],
    exit_prompt="Answer both on your whiteboard. Show the renaming and the unit.",
    exit_questions=("A bottle has 5/6 L. You drink 1/2 L. How much is left?",
                    "A recipe uses 1/4 cup butter and 3/8 cup sugar. How much "
                    "altogether?"),
    exit_blanks=["Renamed: ____", "Answer: ____"],
    exit_size=22,
    exit_notes=[
        "SAY:",
        "- Last task of the week, on your whiteboard.",
        "- Show the renaming line, the answer, and the unit.",
        "",
        "DO:",
        "- 4 minutes, silent and independent.",
        "- Hold the boards up so you can scan the room.",
        "",
        "TEACHER NOTES:",
        "Answers: 5/6 minus 3/6 is 2/6, which is 1/3 of a litre. 2/8 plus 3/8 is",
        "5/8 of a cup.",
        "",
        "WATCH FOR:",
        "- Answers with no unit, and subtraction answers that grew.",
    ],
    reflect_criteria=["I can find the fractions in a word problem.",
                      "I can rename fractions so I can add or subtract them.",
                      "I can solve a problem and check that my answer makes sense."],
    reflect_question="Turn and talk: what is your check that an answer makes sense?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how you check an answer makes sense.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers to close the week.",
    ],
)
