"""Week 8, Session 3 - Adding and Subtracting Fractions (Year 6)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, step_chip, textbox,
    vocab_card,
)
import _frac_vis as V
from _w8f_common import built, hinge, reteach

SESSION = 3


# ======================================================================================
# Shared frame: rename one fraction, then combine
# ======================================================================================

def solve_by_renaming(prs, title, prompt, step_texts, rename, equation, bar,
                      answer_text, rule_text, note_lines, icon_name="teacher",
                      extra_icons=()):
    """Left column builds the reasoning; right column builds rename, sum, bar."""
    eq_x = 6.90 + (5.40 - V.frac_row_w(equation, size=26)) / 2.0

    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.10, "Step 1"),
                textbox(sl, 2.45, 2.17, 4.10, 0.62, step_texts[0], size=19,
                        color=BLACK),
                V.rename_pair(sl, 7.40, 2.70, rename[0], rename[1], rename[2],
                              rename[3], rename[4], size=28),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.05, "Step 2"),
                textbox(sl, 2.45, 3.12, 4.10, 0.62, step_texts[1], size=19,
                        color=BLACK),
                V.frac_row(sl, eq_x, 4.60, equation, size=26)[0],
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.00, "Step 3"),
                textbox(sl, 2.45, 4.07, 4.10, 0.62, step_texts[2], size=19,
                        color=BLACK),
                V.frac_bar(sl, 6.90, 5.80, 5.40, 0.46, bar[0], bar[1], label=bar[2],
                           label_side="bottom", label_size=15, fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 4.95, 5.30, answer_text, size=28),
                V.rule_banner(sl, 0.95, 5.82, 5.30, rule_text, size=17),
            )),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt,
                 extra_icons=extra_icons)


# ======================================================================================
# Daily Review - fractions and decimals
# ======================================================================================

def dr_model(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.frac_bar(sl, 2.60, 2.45, 8.00, 0.70, 10, 3,
                                           label="3 parts out of 10 are shaded",
                                           label_side="bottom")),
            capture(sl, lambda: textbox(
                sl, 2.60, 3.55, 8.00, 0.50,
                "Each part is one tenth, and we have 3 of them.", size=24,
                color=BLACK, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: (
                textbox(sl, 4.20, 4.30, 2.20, 0.55, "O  .  t", size=24, bold=True,
                        color=BLUE, align=PP_ALIGN.CENTER),
                textbox(sl, 4.20, 4.85, 2.20, 0.60, "0  .  3", size=34, bold=True,
                        color=BLACK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: V.answer_banner(sl, 6.90, 4.70, 4.60,
                                                "3/10 = 0.3", size=30)),
        ]

    return built(prs, "Daily Review: write 3/10 as a decimal", "teacher", draw, [
        "SAY:",
        "- Daily Review. Fractions and decimals today.",
        "- Three tenths means three parts out of ten equal parts.",
        "- Tenths have their own place-value column, just after the point.",
        "",
        "DO:",
        "- Point to the tenths column as you say the word tenths.",
        "",
        "CLICK 1 - the bar with 3 of the 10 parts shaded.",
        "CLICK 2 - name the part: each one is a tenth.",
        "CLICK 3 - the place-value columns, ones and tenths.",
        "CLICK 4 - the answer, 0 point 3.",
    ], prompt="Tenths sit in the first column after the decimal point.")


def dr_turn_a(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.frac_line(
                sl, 1.80, 3.60, 9.80, 10,
                labels={0: "0", 1: "0.1", 2: "0.2", 3: "0.3", 4: "0.4", 5: "0.5",
                        6: "0.6", 7: "0.7", 8: "0.8", 9: "0.9", 10: "1"},
                label_size=13)["line"]),
            capture(sl, lambda: V.frac_line(
                sl, 1.80, 3.60, 9.80, 10, labels={},
                marks=[(2.5, "0.25", BLUE), (4, "0.4", ORANGE),
                       (6, "0.6", GREEN)])["marks"]),
            capture(sl, lambda: V.answer_banner(
                sl, 2.60, 4.70, 8.00, "0.25  <  0.4  <  0.6", size=30)),
        ]

    return built(prs, "Your turn: order 0.4, 0.25 and 0.6", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Put 0 point 4, 0 point 2 5 and 0 point 6 in order, smallest",
        "  first.",
        "- Read the tenths column first, then the hundredths.",
        "",
        "DO:",
        "- 60 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the tenths line.",
        "CLICK 2 - where each number sits.",
        "CLICK 3 - the order.",
        "",
        "WATCH FOR:",
        "- Students who say 0.25 is biggest because 25 is the biggest number.",
    ], prompt="Put them on the line first, then read left to right.")


def dr_turn_b(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.frac_bar(sl, 2.60, 2.55, 8.00, 0.62, 4, 2,
                                           label="2/4", label_side="bottom")),
            capture(sl, lambda: V.frac_bar(sl, 2.60, 3.65, 8.00, 0.62, 2, 1,
                                           label="1/2", label_side="bottom",
                                           fill=BLUE)),
            capture(sl, lambda: (
                V.answer_banner(sl, 2.60, 4.80, 8.00,
                                "Yes - the shaded lengths match", size=28),
                icon(sl, "tick", 11.10, 4.72, 0.72),
            )),
        ]

    return built(prs, "Your turn: is 2/4 the same as 1/2?", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Is two quarters the same as one half?",
        "- Draw a bar on your whiteboard if that helps you decide.",
        "",
        "DO:",
        "- 45 seconds, then chin it.",
        "",
        "CLICK 1 - two quarters shaded.",
        "CLICK 2 - one half shaded on the same length.",
        "CLICK 3 - the answer: the shaded lengths match, so they are equivalent.",
        "",
        "TEACHER NOTES:",
        "This one sets up today's move: renaming a fraction without changing it.",
    ], prompt="Draw both on the same length bar, then compare.")


# ======================================================================================
# Number Fluency - decimal division
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 9.6 ÷ 6",
    icon_name="teacher",
    divisor="6",
    digits=["9", ".", "6"],
    headers=["O", "", "t"],
    quotient=["1", ".", "6"],
    steps=[
        dict(q=(1, "."), text="Point straight up first."),
        dict(q=(0, "1"),
             text="9 ones divided by 6 is 1 one. There are 3 ones left over."),
        dict(rn=(2, "3"), flag="3 ones become 30 tenths",
             text="Rename the 3 ones as 30 tenths. 30 tenths and 6 tenths is "
                  "36 tenths."),
        dict(q=(2, "6"), text="36 tenths divided by 6 is 6 tenths."),
    ],
    answer="9.6 ÷ 6 = 1.6",
    check="Check: 1.6 x 6 = 9.6",
    note_lines=[
        "SAY:",
        "- Watch me. 9 point 6 divided by 6.",
        "- Three ones are left over this time. Three ones is thirty tenths.",
        "",
        "CLICK 1 - the point.",
        "CLICK 2 - 9 ones divided by 6 is 1 one, 3 ones left.",
        "CLICK 3 - rename 3 ones as 30 tenths, so tenths holds 36.",
        "CLICK 4 - 36 tenths divided by 6 is 6 tenths.",
        "CLICK 5 - the answer, 1 point 6.",
        "",
        "TEACHER NOTES:",
        "Each one left over is worth ten tenths. Count it out loud the first time.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 7.2 ÷ 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["7", ".", "2"],
    headers=["O", "", "t"],
    quotient=["1", ".", "8"],
    steps=[
        dict(q=(1, "."), text="Point straight up first."),
        dict(q=(0, "1"),
             text="7 ones divided by 4 is 1 one. There are 3 ones left over."),
        dict(rn=(2, "3"), flag="3 ones become 30 tenths",
             text="Rename the 3 ones as 30 tenths. 30 and 2 is 32 tenths."),
        dict(q=(2, "8"), text="32 tenths divided by 4 is 8 tenths."),
    ],
    answer="7.2 ÷ 4 = 1.8",
    check="Check: 1.8 x 4 = 7.2",
    note_lines=[
        "SAY:",
        "- Your turn in your fluency book. 7 point 2 divided by 4.",
        "",
        "DO:",
        "- 90 seconds. Check the renamed digit is written into the tenths column.",
        "",
        "CLICK 1 - the point.",
        "CLICK 2 - 7 ones divided by 4 is 1 one, 3 left over.",
        "CLICK 3 - rename 3 ones as 30 tenths, so tenths holds 32.",
        "CLICK 4 - 32 tenths divided by 4 is 8 tenths.",
        "CLICK 5 - the answer, 1 point 8.",
        "",
        "WATCH FOR:",
        "- Students who stop and write a remainder instead of renaming.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="7",
        digits=["8", ".", "4"],
        headers=["O", "", "t"],
        quotient=["1", ".", "2"],
        renames={2: "1"},
        answer="8.4 ÷ 7 = 1.2",
        hints=["Point straight up first.",
               "8 ones divided by 7 is 1 one, 1 one left over.",
               "Rename 1 one as 10 tenths, so tenths holds 14."],
    ),
    questions=[
        ("8.8 ÷ 4", "2.2"),
        ("9.6 ÷ 8", "1.2"),
        ("13.5 ÷ 5", "2.7"),
        ("12.6 ÷ 7", "1.8"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- The last two start with a two-digit number, so begin in the tens column.",
        "",
        "DO:",
        "- 5 to 6 minutes. Circulate.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Question 4: 1 ten will not share into 7, so it renames straight into ones.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.frac_bar(sl, 3.20, 2.35, 7.60, 0.58, 2, 1,
                                           label="1/2", label_side="left")),
            capture(sl, lambda: V.frac_bar(sl, 3.20, 3.15, 7.60, 0.58, 4, 1,
                                           label="1/4", label_side="left",
                                           fill=BLUE)),
            capture(sl, lambda: textbox(
                sl, 2.20, 3.95, 9.60, 0.44,
                "Different sized parts - we cannot add them yet.", size=22,
                bold=True, color=RED, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: V.frac_bar(sl, 3.20, 4.55, 7.60, 0.58, 4, 2,
                                           label="1/2 = 2/4", label_side="left")),
            capture(sl, lambda: V.rule_banner(
                sl, 2.60, 5.55, 8.80,
                "Make the parts the same size first, then add the tops.")),
        ]

    return built(prs, "Can we add these straight away?", "choral", draw, [
        "SAY:",
        "- Here is one half, and here is one quarter. I want to add them.",
        "- Look at the pieces. They are different sizes, so I cannot just add",
        "  the tops.",
        "- Watch. If I cut the half into quarters it becomes two quarters.",
        "- Now the parts match, and adding is easy.",
        "",
        "DO:",
        "- Point at the two different-sized pieces before you rename.",
        "- Choral response: can we add halves and quarters straight away?",
        "",
        "CLICK 1 - the half.",
        "CLICK 2 - the quarter.",
        "CLICK 3 - the problem: different sized parts.",
        "CLICK 4 - the half renamed as two quarters.",
        "CLICK 5 - the rule for today.",
        "",
        "WATCH FOR:",
        "- Students who want to answer 2/6 by adding tops and bottoms.",
    ], prompt="1/2 and 1/4. Look at the size of the parts before you answer.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_common(sl, cx, cy, cw, ch):
    V.frac_bar(sl, cx - 2.05, cy + 0.40, 4.05, 0.52, 6, 2)
    textbox(sl, cx - 2.05, cy + 1.00, 4.05, 0.32, "2/6", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 2.05, cy + 1.38, 4.05, 0.52, 6, 3, fill=BLUE)
    textbox(sl, cx - 2.05, cy + 1.98, 4.05, 0.32, "3/6 - same size parts", size=16,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_unrelated(sl, cx, cy, cw, ch):
    V.frac_bar(sl, cx - 2.05, cy + 0.40, 4.05, 0.52, 3, 1)
    textbox(sl, cx - 2.05, cy + 1.00, 4.05, 0.32, "thirds", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 2.05, cy + 1.38, 4.05, 0.52, 7, 1, fill=BLUE)
    textbox(sl, cx - 2.05, cy + 1.98, 4.05, 0.32, "sevenths - cuts do not line up",
            size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words for today.",
    "- A common denominator means both fractions have the same bottom number, so",
    "  the parts are the same size.",
    "- Unrelated denominators means neither bottom divides into the other.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Point to the matching cuts, then to the cuts that do not line up.",
]


def vocab_common(prs):
    def example(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 6, 2, label="2/6",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 6, 3, label="3/6",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "Same bottom, so 2/6 + 3/6 = 5/6.", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 2, 1, label="1/2",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 3, 1, label="1/3",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "Different sized parts - rename before adding.", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Common denominator",
        "Both fractions have the same bottom number, so the parts are the same size.",
        ["Sixths and sixths.", "Add the tops, keep the bottom."],
        ["Halves and thirds do not match,", "so they cannot be added yet."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Common denominator. Say it with me.",
            "- Common means shared. Both fractions share the same bottom number.",
            "- When the parts are the same size, adding is just counting the pieces.",
            "",
            "DO:",
            "- Point along both bars and count the shaded parts out loud.",
            "",
            "WATCH FOR:",
            "- Students who add the bottoms as well as the tops.",
        ])


def vocab_unrelated(prs):
    def example(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 3, 1, label="thirds",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 7, 1, label="sevenths",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34, "3 x 7 = 21, so use twenty-firsts",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 3, 1, label="thirds",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 6, 2, label="sixths",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "3 and 6 are related - just double.", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Unrelated denominators",
        "Neither bottom number divides into the other, so multiply them to find a "
        "common one.",
        ["3 and 7 are unrelated.", "3 x 7 = 21 works for both."],
        ["3 and 6 are related,", "so doubling is enough."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Unrelated denominators. Say it with me.",
            "- Unrelated means neither bottom number divides into the other.",
            "- Three and seven are unrelated, so I multiply them: three sevens are",
            "  twenty-one. Both fractions can be renamed into twenty-firsts.",
            "",
            "DO:",
            "- Ask for a common bottom for 4 and 5. Take 20 as a choral response.",
            "",
            "WATCH FOR:",
            "- Students who multiply the bottoms when the fractions are already",
            "  related. It still works, just with bigger numbers.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    return solve_by_renaming(
        prs, "Watch me: 1/2 + 1/6",
        "6 is a multiple of 2, so these bottom numbers are related.",
        ["6 is a multiple of 2. Rename 1/2 into sixths.",
         "Now both are sixths, so the parts match.",
         "Add the tops and keep the bottom the same."],
        (1, 2, 3, 6, "x 3"),
        [(3, 6), "+", (1, 6), "=", (4, 6)],
        (6, 4, "4/6  (that is 2/3)"),
        "1/2  +  1/6  =  4/6",
        "Add the tops. The bottom stays.",
        [
            "SAY:",
            "- Watch me add one half and one sixth.",
            "- The parts are different sizes, so I rename first.",
            "- Six is a multiple of two, so one half becomes three sixths.",
            "- Now three sixths plus one sixth. The parts match, so I add the tops:",
            "  three and one is four.",
            "- Four sixths. The bottom stays at six because the parts did not change",
            "  size.",
            "",
            "DO:",
            "- Cover the bottom numbers with your hand as you add the tops.",
            "",
            "CLICK 1 - rename 1/2 into sixths.",
            "CLICK 2 - the sum, now both in sixths.",
            "CLICK 3 - the answer on the bar.",
            "CLICK 4 - the answer and the rule.",
            "",
            "MISCONCEPTION:",
            "Adding the bottoms gives 2/8, which is smaller than the 1/2 we started",
            "with. Say that out loud - an answer cannot be smaller than one of the",
            "parts being added.",
        ])


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.10, "Step 1"),
                textbox(sl, 2.45, 2.17, 4.10, 0.62,
                        "3 and 7 are unrelated. Neither divides into the other.",
                        size=19, color=BLACK),
                V.frac_row(sl, 7.60, 2.20, [(2, 3), "+", (2, 7)], size=30)[0],
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.05, "Step 2"),
                textbox(sl, 2.45, 3.12, 4.10, 0.62,
                        "Multiply the bottoms: 3 x 7 = 21.", size=19, color=BLACK),
                textbox(sl, 6.90, 3.75, 5.40, 0.44, "3 x 7 = 21", size=26, bold=True,
                        color=RED, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.00, "Step 3"),
                textbox(sl, 2.45, 4.07, 4.10, 0.62,
                        "Golden rule: do the same to the top.", size=19,
                        color=BLACK),
                V.frac_row(sl, 6.90, 4.35, [(2, 3), "=", (14, 21)], size=26)[0],
                V.frac_row(sl, 9.90, 4.35, [(2, 7), "=", (6, 21)], size=26)[0],
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 4.95, 5.30, "2/3  +  2/7  =  20/21",
                                size=26),
                V.rule_banner(sl, 0.95, 5.82, 5.30,
                              "14 + 6 = 20, and the bottom stays 21.", size=17),
                V.frac_row(sl, 7.30, 5.55, [(14, 21), "+", (6, 21), "=", (20, 21)],
                           size=24)[0],
            )),
        ]

    return built(prs, "Watch me: 2/3 + 2/7", "teacher", draw, [
        "SAY:",
        "- Now a harder pair: two thirds plus two sevenths.",
        "- Three and seven are unrelated. Neither one divides into the other.",
        "- So I multiply the bottoms. Three sevens are twenty-one. Both fractions",
        "  can live in twenty-firsts.",
        "- Golden rule: whatever I do to the bottom, I do to the top. Two thirds",
        "  times seven on both is fourteen twenty-firsts.",
        "- Two sevenths times three on both is six twenty-firsts.",
        "- Now the parts match. Fourteen and six is twenty. Twenty twenty-firsts.",
        "",
        "DO:",
        "- Write 3 x 7 = 21 big on the board as you say it.",
        "",
        "CLICK 1 - the two unrelated fractions.",
        "CLICK 2 - multiply the bottoms to find 21.",
        "CLICK 3 - rename both fractions into twenty-firsts.",
        "CLICK 4 - add the tops for the answer.",
        "",
        "MISCONCEPTION:",
        "Changing only the bottom gives 2/21 + 2/21, which is a much smaller",
        "amount. The golden rule is the fix.",
    ], prompt="These bottom numbers are unrelated. What can we do instead?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                textbox(sl, 1.20, 2.12, 4.60, 0.34,
                        "6 is a multiple of 2, so rename 1/2.", size=17, bold=True,
                        color=RED, align=PP_ALIGN.CENTER),
                V.rename_pair(sl, 1.90, 3.15, 1, 2, 3, 6, "x 3", size=30),
            )),
            capture(sl, lambda: (
                V.frac_row(sl, 6.60, 2.20, [(3, 6), "+", (1, 6), "=", (4, 6)],
                           size=26)[0],
                V.frac_bar(sl, 6.20, 3.50, 5.80, 0.52, 6, 4, label="4/6",
                           label_side="bottom", label_size=15, fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.20, 4.45, 5.10, "4/6  (or 2/3)", size=28,
                                h=0.68),
                icon(sl, "tick", 11.55, 4.42, 0.66),
            )),
        ]

    return hinge(
        prs,
        "What is 1/2 + 1/6?",
        "Rename first so the parts are the same size.",
        draw,
        "Answering 2/8 by adding the tops and the bottoms",
        "1 + 1 = 2 and 2 + 6 = 8 feels like the obvious move, because that is how "
        "whole numbers behave. But the bottom number names the size of the parts, "
        "not a quantity to be added. Point out that 2/8 is smaller than the 1/2 we "
        "started with - an answer cannot be less than one of the parts you added.",
        [
            "SAY:",
            "- Whiteboards. One half plus one sixth.",
            "- Rename first so the parts are the same size.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan before you click.",
            "",
            "CLICK 1 - rename 1/2 into sixths.",
            "CLICK 2 - the sum and the bar.",
            "CLICK 3 - the answer, 4/6 or 2/3.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 4/6 or 2/3.",
            "PIVOT if the room writes 2/8 - use the optional re-teach slide that",
            "follows, then re-check with 1/2 plus 1/4.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.frac_bar(sl, 3.20, 2.30, 7.60, 0.55, 2, 1, label="1/2 on its own",
                   label_side="left", label_size=15)
        V.frac_bar(sl, 3.20, 3.20, 7.60, 0.55, 8, 2, label="2/8 - the wrong answer",
                   label_side="left", label_size=15, fill=BLUE)
        textbox(sl, 2.20, 3.94, 9.60, 0.40,
                "2/8 is SMALLER than the 1/2 we started with.", size=20, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        V.frac_bar(sl, 3.20, 4.55, 7.60, 0.55, 6, 4, label="4/6 - the right answer",
                   label_side="left", label_size=15)
        V.rule_banner(sl, 2.60, 5.40, 8.80,
                      "Add the tops only. The bottom names the size of the parts.")
        textbox(sl, 0.95, 6.30, 11.40, 0.42,
                "Re-check together: what is 1/2 + 1/4?", size=21, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Why 1/2 + 1/6 is not 2/8",
                   "Adding the bottoms makes the answer smaller than what we started "
                   "with.", draw, [
                       "SAY:",
                       "- Here is one half on its own.",
                       "- Here is two eighths, the answer we get by adding the bottoms.",
                       "- Two eighths is shorter than one half. But we ADDED something,",
                       "  so the answer has to be bigger, not smaller.",
                       "- The real answer is four sixths, and that is longer than a half.",
                       "",
                       "DO:",
                       "- Point along all three shaded lengths in order.",
                       "- Re-check together with one half plus one quarter.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return solve_by_renaming(
        prs, "Together: 5/8 - 1/4",
        "With your partner: rename first, then take away.",
        ["8 is a multiple of 4. Rename 1/4 into eighths.",
         "Now both are eighths: 5/8 take away 2/8.",
         "Take the tops away and keep the bottom."],
        (1, 4, 2, 8, "x 2"),
        [(5, 8), "-", (2, 8), "=", (3, 8)],
        (8, 3, "3/8"),
        "5/8  -  1/4  =  3/8",
        "Subtract the tops. The bottom stays.",
        [
            "SAY:",
            "- Your turn with me. Five eighths take away one quarter.",
            "- Talk with your partner first: which fraction needs renaming?",
            "",
            "DO:",
            "- 2 minutes with a partner. Take an answer before you click.",
            "",
            "CLICK 1 - rename 1/4 into eighths.",
            "CLICK 2 - the subtraction, now both in eighths.",
            "CLICK 3 - the answer on the bar.",
            "CLICK 4 - the answer and the rule.",
            "",
            "WATCH FOR:",
            "- Pairs who subtract the bottoms as well. Send them to the bar.",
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
                        "5 and 3 are unrelated: 5 x 3 = 15.", size=17, bold=True,
                        color=RED, align=PP_ALIGN.CENTER),
                V.rename_pair(sl, 1.20, 3.15, 2, 5, 6, 15, "x 3", size=28),
                V.rename_pair(sl, 3.90, 3.15, 1, 3, 5, 15, "x 5", size=28),
            )),
            capture(sl, lambda: (
                V.frac_row(sl, 6.60, 2.25, [(6, 15), "+", (5, 15), "=", (11, 15)],
                           size=26)[0],
                V.frac_bar(sl, 6.20, 3.55, 5.80, 0.50, 15, 11, label="11/15",
                           label_side="bottom", label_size=15, fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.20, 4.50, 5.10, "11/15", size=28, h=0.66),
                icon(sl, "tick", 11.55, 4.46, 0.66),
            )),
        ]

    return hinge(
        prs,
        "What is 2/5 + 1/3?",
        "These bottom numbers are unrelated. Multiply them first.",
        draw,
        "Changing the bottom but not the top: 2/15 + 1/15",
        "Students find the common bottom of 15 correctly, then copy the original "
        "numerators straight across. That silently shrinks both fractions - 2/5 is "
        "six times bigger than 2/15. The golden rule fixes it: whatever you "
        "multiply the bottom by, multiply the top by the same number.",
        [
            "SAY:",
            "- Whiteboards. Two fifths plus one third.",
            "- Five and three are unrelated, so multiply the bottoms first.",
            "",
            "DO:",
            "- 90 seconds. Show me on three, two, one.",
            "",
            "CLICK 1 - both fractions renamed into fifteenths.",
            "CLICK 2 - the sum and the bar.",
            "CLICK 3 - the answer, 11/15.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 11/15.",
            "PIVOT if students change only the bottoms - use the optional re-teach",
            "slide that follows, then re-check with 1/4 plus 2/3.",
        ])


def reteach_2(prs):
    def draw(sl):
        V.panel(sl, 1.10, 2.15, 5.30, 3.00, fill=V.PALE_GREEN, line=GREEN,
                line_w=1.5)
        textbox(sl, 1.25, 2.26, 5.00, 0.36, "Right - both numbers changed", size=18,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        V.rename_pair(sl, 2.60, 3.20, 2, 5, 6, 15, "x 3", size=30)

        V.panel(sl, 6.90, 2.15, 5.30, 3.00, fill=V.PALE_RED, line=RED, line_w=1.5)
        textbox(sl, 7.05, 2.26, 5.00, 0.36, "Wrong - only the bottom changed",
                size=18, bold=True, color=RED, align=PP_ALIGN.CENTER)
        V.frac_row(sl, 8.35, 3.10, [(2, 5), "=", (2, 15)], size=30)
        textbox(sl, 7.05, 4.60, 5.00, 0.34, "2/15 is much smaller than 2/5", size=16,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

        V.rule_banner(sl, 2.60, 5.32, 8.80,
                      "Whatever you do to the bottom, do the same to the top.")
        textbox(sl, 0.95, 6.02, 11.40, 0.40,
                "The amount must stay the same - only the name for it changes.",
                size=20, color=BLACK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 6.52, 11.40, 0.40,
                "Re-check together: rename 1/4 into twelfths.", size=21, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "The golden rule",
                   "Finding the common bottom is only half the job.", draw, [
                       "SAY:",
                       "- Finding the common bottom number is only half the job.",
                       "- On the left, both numbers were multiplied by three. Two fifths",
                       "  becomes six fifteenths, and that is the same amount.",
                       "- On the right, only the bottom changed. Two fifteenths is a much",
                       "  smaller amount, so the answer will be wrong.",
                       "",
                       "DO:",
                       "- Trace both arrows on the correct version.",
                       "- Re-check by renaming one quarter into twelfths.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    """Fits the 4.45in x 3.75in space inside the You Do worked-example panel."""
    rename = [(1, 2), "=", (3, 6)]
    total = [(3, 6), "+", (1, 6), "=", (4, 6)]
    textbox(sl, x + 0.25, y, 4.45, 0.34, "Work out 1/2 + 1/6", size=18, bold=True,
            color=BLACK)
    textbox(sl, x + 0.25, y + 0.36, 4.45, 0.28,
            "6 is a multiple of 2, so rename 1/2.", size=13, color=RED)
    V.frac_row(sl, x + 0.25 + (4.45 - V.frac_row_w(rename, size=20)) / 2.0, y + 0.68,
               rename, size=20)
    V.frac_row(sl, x + 0.25 + (4.45 - V.frac_row_w(total, size=20)) / 2.0, y + 1.66,
               total, size=20)
    V.frac_bar(sl, x + 0.35, y + 2.66, 4.20, 0.40, 6, 4, fill=BLUE)
    V.answer_banner(sl, x + 0.25, y + 3.14, 4.45, "= 4/6  (or 2/3)", size=22, h=0.44)


SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Fractions: Adding and Subtracting Fractions",
    header_notes=[
        "SAY:",
        "- So far this week we have compared fractions and renamed them.",
        "- Today we use renaming to add and subtract them.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 3 of 4. The launch rebuilds the renaming idea, so a",
        "student joining here can still follow.",
    ],
    review_focus="Fractions & Decimals",
    review_divider_notes=[
        "SAY:",
        "- Daily Review. Fractions and decimals. Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "The last question sets up today's renaming move.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Adding Different Parts",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard and the printed fraction wall.",
        "",
        "DO:",
        "- Hand out the fraction wall before you start.",
    ],
    launch=launch,
    intention="We are learning to add and subtract fractions, including ones with "
              "unrelated denominators.",
    criteria=["I can add or subtract fractions that have the same bottom number.",
              "I can rename one fraction so two fractions share a bottom number.",
              "I can add and subtract fractions with unrelated bottom numbers."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is reachable for everyone. Criterion 3 is the stretch.",
    ],
    word_a="Common denominator",
    word_b="Unrelated denominators",
    mini_a=mini_common,
    mini_b=mini_unrelated,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_common,
    vocab_b=vocab_unrelated,
    explore_title="Adding and Subtracting Fractions",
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
    you_do_title="Your turn: adding and subtracting fractions",
    you_do_steps=["First: look at the bottom numbers.",
                  "Next: rename so the parts match.",
                  "Then: add or subtract the tops, keep the bottom."],
    you_do_columns=[
        ("mild", "Mild", ["3/8 + 2/8", "1/2 + 1/4", "5/6 - 1/6"],
         "Enabling Scaffold - the bars are drawn for you."),
        ("warm", "Warm", ["1/2 + 1/6", "5/8 - 1/4", "2/3 + 1/6"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["2/3 + 2/7", "3/4 - 2/5", "Explain the golden rule"],
         "Extension - unrelated bottoms and reasoning."),
    ],
    you_do_callout="Same-size parts first, then add the tops!",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Copy the set-out from the worked example on the left.",
        "- Show the renaming line before the answer line.",
        "",
        "DO:",
        "- Hand out the sheets. Circulate and check the bottoms are not being added.",
        "",
        "WATCH FOR:",
        "- Answers where the bottom number changed during the addition.",
    ],
    exit_prompt="Answer both on your whiteboard. Show the renaming line.",
    exit_questions=("Work out 5/8 - 1/4.", "Work out 1/3 + 1/6."),
    exit_blanks=["Renamed: ____", "Answer: ____"],
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard. Show the renaming before the answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Hold the boards up so you can scan the room.",
        "",
        "TEACHER NOTES:",
        "Answers: 5/8 minus 2/8 is 3/8. 2/6 plus 1/6 is 3/6, which is 1/2.",
        "",
        "WATCH FOR:",
        "- Students who add or subtract the bottom numbers.",
    ],
    reflect_criteria=["I can add or subtract fractions that have the same bottom "
                      "number.",
                      "I can rename one fraction so two fractions share a bottom "
                      "number.",
                      "I can add and subtract fractions with unrelated bottom "
                      "numbers."],
    reflect_question="Turn and talk: why does the bottom number stay the same when "
                     "we add?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why the bottom number does not change",
        "  when we add.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
    ],
)
