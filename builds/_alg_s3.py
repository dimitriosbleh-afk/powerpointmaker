"""
Session 3 - Multiplication and Division Undo Each Other (Year 3/4, Term 4
Week 3).

Core: VC2M3A03 - multiplication facts for 3, 4, 5 and 10 and their related
division facts; VC2M4A02 - facts to 10 x 10, their patterns and strategies
(arrays, turning the array, splitting 7 into 2 and 5).

Floor: VC2M2A03 / A04 - twos facts by doubling and halving, multiplication as
repeated addition. Ceiling: VC2M5A01 / A02 - the inverse with larger numbers
(240 / 20 by thinking 20 x box = 240) and the associative property.

The same move as Session 1, one operation pair over: to undo a division,
multiply. Both hinges check it - one on the fact family, one on the unknown.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
import _alg_vis as AL
import _ang_vis as ANG
import _frac_vis as V
from _alg_vis import big, step_at
from _alg_common import (
    do_now, organiser,
    built, hinge, reteach, review_slide, vocab_card, you_do_extension,
    you_do_parts,
)

BOX = AL.BOX
X = "×"
DIV = "÷"


# ======================================================================================
# Daily Review - angles: turns compared to right angles
# ======================================================================================

def _dial(fraction):
    def draw(sl, x, y, w, h):
        ANG.turn_dial(sl, x + w / 2.0, y + h * 0.44, min(h * 0.40, 1.05),
                      fraction, start_label=False)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Turns and Right Angles",
        "Grey is where the pointer started. Red is where it finished. Name the "
        "turn and say how many right angles.",
        [
            {"q": "How many right angles?", "a": "Quarter: 1 right angle",
             "draw": _dial(0.25)},
            {"q": "How many right angles?", "a": "Half: 2 right angles",
             "draw": _dial(0.5)},
            {"q": "How many right angles?", "a": "3/4 turn: 3 right angles",
             "draw": _dial(0.75)},
            {"q": "How many right angles?", "a": "Full: 4 right angles",
             "draw": _dial(1.0)},
        ],
        [
            "SAY:",
            "- Daily Review. Angles from earlier this term.",
            "- A quarter turn is the same as one right angle.",
            "- For each dial, name the turn and say how many right angles it is.",
            "",
            "DO:",
            "- About 20 seconds per dial, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "A half turn is bigger than a right angle - it is two of them. Ask a",
            "student to show each turn with their arm.",
            "",
            "WATCH FOR:",
            "- Number 3 named as a three turn. It is three quarters of a full turn.",
        ],
        question_size=16,
        answer_size=15,
        columns=4,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Sessions 1 and 2",
        [
            {"q": "9 + 7 = %s + 10" % BOX, "a": "%s = 6" % BOX},
            {"q": "%s - 30 = 25" % BOX, "a": "%s = 55" % BOX},
        ],
        [
            "SAY:",
            "- Do Now. Two missing numbers from earlier this week.",
            "- Ask yourself the four questions. Boards up on three.",
            "",
            "TEACHER NOTES:",
            "Answers: 6 (both sides are 16) and 55 (25 + 30).",
            "Ask: which move did you use for each?",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
        ],
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 6 and 7
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 6 and 7"

FLUENCY_MODEL = dict(
    title="I Do: Counting in Sixes",
    icon_name="teacher",
    prompt="Watch the ones digits. What do you notice?",
    items=[6, 12, 18, 24, 30, 36, 42, 48, 54, 60],
    step_text="+6",
    steps=[
        {"show": [0, 1], "flag": 1,
         "text": "6 + 6 is 12 ones. Rename: 10 ones become 1 ten, so 12."},
        {"show": [2, 3, 4], "text": "Keep adding 6: 18, 24, 30."},
        {"show": [5, 6, 7, 8, 9], "text": "36, 42, 48, 54, 60."},
    ],
    rule="Multiples of 6 are all even. The ones go 6, 2, 8, 4, 0, then repeat.",
    note_lines=[
        "SAY:",
        "- New multiples this week: sixes. Count with me.",
        "- 6, and 6 more is 12 ones. 10 ones become 1 ten. 12.",
        "- Keep going to 60.",
        "- Look at the ones digits. What do you notice?",
        "",
        "DO:",
        "- Choral count each box as it appears.",
        "",
        "CLICK 1 - 6 and 12, with the rename.",
        "CLICK 2 - 18, 24, 30.",
        "CLICK 3 - 36 to 60.",
        "BEFORE CLICK 4 - boards: what do you notice about the ones "
        "digits?",
        "CLICK 4 - the pattern.",
        "",
        "TEACHER NOTES:",
        "Every multiple of 6 is double a multiple of 3: 3, 6, 9 doubled is 6,",
        "12, 18. Mention it if students know their threes.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 7",
    icon_name="whiteboard",
    items=[7, 14, None, 28, 35, None, 49, None, 63, 70],
    step_text="+7",
    prompt="Write the three missing numbers on your whiteboard.",
    steps=[
        {"fill": [(2, "21")], "flag": 2,
         "text": "14 + 7: 4 ones and 7 ones is 11 ones. Rename 10 ones: 21."},
        {"fill": [(5, "42")], "flag": 5, "text": "35 + 7 = 42. Rename again."},
        {"fill": [(7, "56")], "flag": 7, "text": "49 + 7 = 56."},
    ],
    rule="Multiples of 7: every ones digit shows up once before 70.",
    note_lines=[
        "SAY:",
        "- Your turn. Count in sevens and fill the red boxes.",
        "- Boards up when you have all three.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 21, 42 and 56.",
        "",
        "CLICK 1 - 21, and the rename.",
        "CLICK 2 - 42, and the rename.",
        "CLICK 3 - 56, and the rename.",
        "CLICK 4 - the pattern.",
        "",
        "WATCH FOR:",
        "- Boards showing 11 instead of 21. That student added the ones and",
        "  dropped the ten that was already there.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 6 and 7",
    worked=dict(
        items=[42, 48, 54, None, None],
        step_text="+6",
        answers={3: "60", 4: "66"},
        caption="42, 48, 54, 60, 66",
        hints=[
            "First, find the jump: 48 - 42 = 6.",
            "Next, add the jump to the last number.",
            "Then, check the jump is the same every time.",
        ],
    ),
    questions=[
        ("6, 12, 18, __, __", "24, 30"),
        ("7, 14, 21, __, __", "28, 35"),
        ("30, 36, __, 48, __", "42, 54"),
        ("35, 42, __, __, 63", "49, 56"),
        ("60, 54, __, __, 36", "48, 42"),
        ("Is 45 a multiple of 6?", "No: 42, 48. Sixes are even."),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Number 5 counts back. Check which way the jump goes.",
        "",
        "DO:",
        "- 6 to 8 minutes. Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 6 can be answered from the pattern: every multiple of 6 is even,",
        "and 45 is odd.",
    ],
)


# ======================================================================================
# Launch - an egg carton
# ======================================================================================

def launch(prs):
    def draw(sl):
        rows = []
        made = capture(sl, lambda: rows.extend(AL.array(
            sl, 1.20, 2.50, 2, 6, dot=0.55, gap=0.16)))
        return [
            made,
            capture(sl, lambda: big(sl, 6.40, 2.30, 6.00, "6 + 6 = 12", size=32)),
            capture(sl, lambda: big(sl, 6.40, 3.10, 6.00,
                                    "2 rows of 6:  2 %s 6 = 12" % X, size=32)),
            capture(sl, lambda: big(sl, 6.40, 3.90, 6.00,
                                    "Share 12 into 2 rows:  12 %s 2 = 6" % DIV,
                                    size=28, color=GREEN)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.20, 5.60, 11.00,
                "Multiplication and division undo each other.", size=24,
                h=0.70)),
        ]

    return built(
        prs, "How Many Eggs?", "materials", draw,
        [
            "SAY:",
            "- An egg carton. 2 rows, 6 in each row.",
            "- I can add: 6 and 6 is 12.",
            "- Or I can multiply: 2 rows of 6 is 12.",
            "- Now go backwards. Share 12 eggs into 2 rows. 6 in each.",
            "- Times and divide undo each other, just like add and take away.",
            "",
            "DO:",
            "- Hold up a real egg carton or a 2 by 6 tray of counters.",
            "",
            "CLICK 1 - the array.",
            "CLICK 2 - repeated addition.",
            "CLICK 3 - multiplication.",
            "CLICK 4 - division.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember arrays from earlier years; if this feels",
            "new, that is okay - we build it together.",
        ],
        prompt="2 rows of 6 eggs. How many eggs?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_array(sl, cx, top, cw, ch):
    w = AL.array_w(4, dot=0.36, gap=0.14)
    AL.array(sl, cx - w / 2.0, top + 0.55, 3, 4, dot=0.36, gap=0.14)


def mini_family(sl, cx, top, cw, ch):
    AL.fact_lines(sl, cx - 1.75, top + 0.40, 3.50,
                  ["3 %s 4 = 12" % X, "4 %s 3 = 12" % X, "12 %s 3 = 4" % DIV,
                   "12 %s 4 = 3" % DIV], size=22, gap=0.42)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Array. Objects in equal rows and columns.",
    "- Fact family. The facts that use the same three numbers.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "",
    "TEACHER NOTES:",
    "We met fact families for adding in Session 1. Today it is times and",
    "divide.",
]


def vocab_array(prs):
    def example(sl, x, y, w, h):
        aw = AL.array_w(4, dot=0.42, gap=0.16)
        AL.array(sl, x + (w - aw) / 2.0, y + 0.40, 3, 4, dot=0.42, gap=0.16)

    def nonexample(sl, x, y, w, h):
        for row, cols in enumerate((4, 2, 3)):
            AL.array(sl, x + 1.70, y + 0.40 + row * 0.58, 1, cols, dot=0.42,
                     gap=0.16, colour=RED)

    return vocab_card(
        prs, "Array",
        "An array is objects in equal rows and columns.",
        ["3 rows of 4 is 12.", "Every row is the same."],
        ["The rows are not the same.", "This is not an array."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An array is objects in equal rows and columns.",
            "- 3 rows, 4 in each row. 12 altogether.",
            "- The non-example has rows of 4, 2 and 3. Not equal, so not an",
            "  array.",
            "",
            "DO:",
            "- Ask: where do you see arrays? Egg cartons, windows, chairs.",
            "",
            "TEACHER NOTES:",
            "Arrays make the fact family visible: turn it to swap the factors,",
            "share it into rows to divide.",
        ],
    )


def vocab_family(prs):
    def example(sl, x, y, w, h):
        AL.array(sl, x + 0.35, y + 0.45, 3, 4, dot=0.30, gap=0.12)
        AL.fact_lines(sl, x + 2.40, y + 0.05, 2.80,
                      ["3 %s 4 = 12" % X, "4 %s 3 = 12" % X, "12 %s 3 = 4" % DIV,
                       "12 %s 4 = 3" % DIV], size=22, gap=0.48)

    def nonexample(sl, x, y, w, h):
        AL.fact_lines(sl, x + 1.30, y + 0.40, 3.40,
                      ["3 %s 4 = 12" % X, "12 %s 2 = 6" % DIV], size=26,
                      gap=0.70, color=RED)

    return vocab_card(
        prs, "Fact family",
        "A fact family is the set of facts that use the same three numbers.",
        ["3, 4 and 12 make four facts.", "Two times facts, two divide facts."],
        ["12 divided by 2 uses a 2.", "2 is not one of the three numbers."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A fact family is all the facts made from the same three numbers.",
            "- 3, 4 and 12: two times facts and two divide facts.",
            "- The non-example brings in a 2. It is a true fact, but not in this",
            "  family.",
            "",
            "DO:",
            "- Point at the array as you read each fact.",
            "",
            "TEACHER NOTES:",
            "In every division fact here the biggest number - the whole - comes",
            "first. Hinge 1 checks that.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.array(sl, 1.20, 2.30, 4, 6, dot=0.38,
                                         gap=0.14))
            + step_at(sl, 6.90, 2.30, 1, "Build 4 rows of 6. Count: 24."),
            capture(sl, lambda: AL.fact_lines(
                sl, 0.95, 4.45, 2.80, ["4 %s 6 = 24" % X, "6 %s 4 = 24" % X],
                size=26))
            + step_at(sl, 6.90, 3.15, 2,
                      "4 rows of 6 is 24. Turn it: 6 rows of 4 is also 24."),
            capture(sl, lambda: AL.fact_lines(
                sl, 3.70, 4.45, 2.80, ["24 %s 4 = 6" % DIV, "24 %s 6 = 4" % DIV],
                size=26, color=GREEN))
            + step_at(sl, 6.90, 4.00, 3,
                      "Share 24 into 4 rows: 6 in each. Into rows of 6: 4 rows."),
            capture(sl, lambda: V.rule_banner(
                sl, 0.95, 6.10, 11.45,
                "One array, four facts. Times and divide undo each other.",
                size=21, h=0.66)),
        ]

    return built(
        prs, "One Array, Four Facts", "teacher", draw,
        [
            "SAY:",
            "- 4 rows, 6 in each row. 24 dots.",
            "- 4 times 6 is 24. If I turn the array, 6 rows of 4 is still 24.",
            "- Now go backwards. Share 24 into 4 rows: 6 in each row.",
            "- Share 24 into rows of 6: 4 rows.",
            "- Same three numbers, four facts.",
            "",
            "DO:",
            "- Build the array with counters on the visualiser and turn the page.",
            "",
            "CLICK 1 - the array.",
            "CLICK 2 - the two times facts.",
            "CLICK 3 - the two divide facts.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Same shape as the bar in Session 1. The whole is 24; the factors are",
            "4 and 6.",
        ],
        prompt="How many facts can one array give us?",
    )


def i_do_2(prs):
    def draw(sl):
        dot, gap = 0.30, 0.08
        rows = []
        made = capture(sl, lambda: rows.extend(AL.array(sl, 1.00, 2.30, 7, 4,
                                                        dot=dot, gap=gap)))
        labels = capture(sl, lambda: [
            textbox(sl, 2.55, 2.30 + r * (dot + gap) - 0.04, 0.80, 0.38,
                    str(4 * (r + 1)), size=16, bold=True, color=RED)
            for r in range(7)])
        return [
            made + step_at(sl, 6.90, 2.30, 1,
                           "Draw rows of 4 until there are 28 dots."),
            capture(sl, lambda: big(sl, 3.50, 2.30, 3.00, "28 %s 4 = %s"
                                    % (DIV, BOX), size=30))
            + step_at(sl, 6.90, 3.15, 2,
                      "Use the fact family: 28 shared into rows of 4."),
            labels + step_at(sl, 6.90, 4.00, 3,
                             "Skip count in 4s: 4, 8, 12 ... 28. That is 7 "
                             "rows."),
            capture(sl, lambda: V.answer_banner(
                sl, 3.50, 3.40, 3.00, "%s = 7" % BOX, size=30, h=0.72))
            + step_at(sl, 6.90, 4.85, 4, "Check: 7 %s 4 = 28." % X),
        ]

    return built(
        prs, "Find the Missing Factor", "teacher", draw,
        [
            "SAY:",
            "- A box times 4 is 28. How many rows of 4 make 28?",
            "- Times and divide are a family, so I can turn it round: 28 divided",
            "  by 4.",
            "- I skip count in fours down the rows: 4, 8, 12, 16, 20, 24, 28.",
            "- 7 rows. So the box is 7. Check: 7 times 4 is 28.",
            "",
            "DO:",
            "- Count the rows out loud with the class as the labels appear.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Where is the box? It is the number of rows. What do I know? 28, rows of 4.",
            "- What undoes times? Divide: 28 divided by 4.",
            "- Check it: 7 times 4 is 28.",
            "",
            "CLICK 1 - the array of 28.",
            "CLICK 2 - the division that finds the box.",
            "CLICK 3 - skip counting down the rows.",
            "CLICK 4 - the answer and the check.",
            "",
            "TEACHER NOTES:",
            "Students who know 7 x 4 can say it straight away. The array is for",
            "the students who cannot yet - and it is the check for everyone.",
        ],
        prompt="%s %s 4 = 28. How many rows of 4?" % (BOX, X),
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "8 %s 5 = 40" % X), ("B", "40 %s 8 = 5" % DIV),
               ("C", "40 %s 5 = 8" % DIV), ("D", "8 %s 40 = 5" % DIV)]

    def draw(sl):
        centres = AL.option_grid(sl, options, y=2.15, h=0.74, size=28)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[3][0], centres[3][1], 6.00,
                                         0.98)]
                    + V.answer_banner(sl, 0.80, 4.02, 4.60, "D is not in it",
                                      size=26, h=0.64)),
            capture(sl, lambda: AL.array(sl, 5.80, 4.00, 5, 8, dot=0.16,
                                         gap=0.06)
                    + [textbox(sl, 7.70, 4.05, 4.70, 1.00,
                               ["5 rows of 8 = 40.", "40 is the whole. It comes "
                                "first when we divide."],
                               size=17, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which is NOT in the fact family?",
        "The family for 5 %s 8 = 40. Show me A, B, C or D." % X,
        draw,
        "Turning division around",
        "Students who miss D think division can be turned around like "
        "multiplication. 5 x 8 and 8 x 5 are both 40, but 40 shared by 8 is "
        "not the same as 8 shared by 40. The whole, 40, comes first.",
        [
            "SAY:",
            "- The fact family for 5 times 8 is 40. Which fact does not belong?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the array: 40 is the whole.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, "
            "sideways or down.",
            "COLD CALL: ask a non-volunteer who chose the right letter: "
            "How do you know? Then the class: Do you agree? Add one "
            "thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        AL.array(sl, 1.00, 2.50, 2, 7, dot=0.42, gap=0.14)
        textbox(sl, 6.00, 2.35, 6.40, 2.00,
                ["2 rows of 7: 7 + 7 = 14.",
                 "So 2 %s 7 = 14. Double 7 is 14." % X,
                 "Halve 14: 14 %s 2 = 7." % DIV],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 4.90, 11.40,
                        "Doubling and halving undo each other.", size=24, h=0.66)

    return reteach(
        prs, "Twos: Double and Halve",
        "2 %s 7 is double 7. 14 %s 2 is half of 14." % (X, DIV),
        draw,
        [
            "SAY:",
            "- Two rows of 7. That is double 7: 7 and 7 is 14.",
            "- Halving undoes doubling. Half of 14 is 7.",
            "- So 2 times 7 is 14, and 14 divided by 2 is 7.",
            "",
            "DO:",
            "- Build 2 rows of 7 counters, then split them back into 2 groups.",
            "- Try next: double 8, then halve 16.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def i_do_3(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.array(sl, 1.00, 2.40, 6, 7, dot=0.30,
                                         gap=0.08, split=2))
            + step_at(sl, 6.90, 2.30, 1,
                      "7 is tricky. Split it into 2 and 5 - facts I know."),
            capture(sl, lambda: [
                textbox(sl, 0.70, 4.70, 1.40, 0.42, "6 %s 2 = 12" % X, size=18,
                        bold=True, color=ORANGE),
                textbox(sl, 2.10, 4.70, 2.20, 0.42, "6 %s 5 = 30" % X, size=18,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER)])
            + step_at(sl, 6.90, 3.15, 2,
                      "6 %s 2 = 12 and 6 %s 5 = 30." % (X, X)),
            capture(sl, lambda: big(sl, 0.90, 5.25, 5.50,
                                    "12 + 30 = 42", size=30, color=GREEN))
            + step_at(sl, 6.90, 4.00, 3, "Join the parts: 12 + 30 = 42."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.90, 6.10, 5.50, "6 %s 7 = 42" % X, size=28, h=0.66))
            + step_at(sl, 6.90, 4.85, 4, "Check: 42 %s 6 = 7." % DIV),
        ]

    return built(
        prs, "Split a Tricky Fact", "teacher", draw,
        [
            "SAY:",
            "- 6 times 7. Sevens are tricky, so I split the 7 into facts I know.",
            "- 7 is 2 and 5. 6 times 2 is 12. 6 times 5 is 30.",
            "- Join the parts: 12 and 30 is 42. So 6 times 7 is 42.",
            "- Check with the inverse: 42 divided by 6 is 7.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Do I know 6 x 7? Not yet. What do I know? Twos and fives.",
            "- 7 is 2 and 5, so I can split the array there.",
            "- Check it: 42 divided by 6 is 7. Yes.",
            "",
            "DO:",
            "- Fold a 6 by 7 array of counters after the second column.",
            "",
            "CLICK 1 - the split array.",
            "CLICK 2 - the two smaller facts.",
            "CLICK 3 - joining them.",
            "CLICK 4 - the answer and the check.",
            "",
            "TEACHER NOTES:",
            "Splitting 7 into 2 and 5 is the Level 4 strategy for sevens (the",
            "distributive property). It is modelled here before the We Do uses it.",
        ],
        prompt="6 %s 7 = ?  Split the 7 into facts we know." % X,
    )


def we_do(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.array(sl, 1.00, 2.35, 8, 7, dot=0.26,
                                         gap=0.06, split=2))
            + step_at(sl, 6.90, 2.30, 1,
                      "Try 7. Split it into 2 and 5, like the I Do."),
            capture(sl, lambda: [
                textbox(sl, 0.70, 4.95, 1.40, 0.42, "8 %s 2 = 16" % X, size=18,
                        bold=True, color=ORANGE),
                textbox(sl, 2.10, 4.95, 2.20, 0.42, "8 %s 5 = 40" % X, size=18,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER)])
            + step_at(sl, 6.90, 3.15, 2,
                      "8 %s 2 = 16 and 8 %s 5 = 40." % (X, X)),
            capture(sl, lambda: big(sl, 0.90, 5.42, 5.50,
                                    "16 + 40 = 56", size=28, color=GREEN))
            + step_at(sl, 6.90, 4.00, 3, "16 + 40 = 56. So 8 %s 7 = 56." % X),
            capture(sl, lambda: V.answer_banner(
                sl, 0.90, 6.14, 5.50, "%s = 7" % BOX, size=28, h=0.64))
            + step_at(sl, 6.90, 4.85, 4, "Check: 56 %s 8 = 7." % DIV),
        ]

    return built(
        prs, "We Do: Split It Together", "turntalk", draw,
        [
            "SAY:",
            "- 8 times a box is 56. Turn and talk: what could the box be?",
            "- Let's test 7, the same way as the I Do: split 7 into 2 and 5.",
            "- Turn and talk: what is 8 times 2? What is 8 times 5?",
            "- 16 and 40. Together that is 56. So the box is 7.",
            "- Check with the inverse: 56 divided by 8 is 7.",
            "",
            "DO:",
            "- Turn and talk before each click. Boards up for 8 x 2 and 8 x 5.",
            "- COLD CALL: after the turn and talk, ask a non-volunteer to explain",
            "  why we split the 7 and not the 8.",
            "",
            "CLICK 1 - the split array.",
            "CLICK 2 - the two smaller facts.",
            "CLICK 3 - joining them.",
            "CLICK 4 - the answer and the check.",
            "",
            "TEACHER NOTES:",
            "Guided practice of the I Do 3 strategy. Students who know 8 x 7 can",
            "say it - the split is the way to check.",
        ],
        prompt="8 %s %s = 56. What is the box?" % (X, BOX),
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "13"), ("B", "5"), ("C", "36"), ("D", "32")]

    def draw(sl):
        centres = AL.option_row(sl, options, y=2.20, h=1.00, size=34)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[2][0], centres[2][1], 2.90,
                                         1.20)]
                    + V.answer_banner(sl, 0.80, 3.42, 5.55, "C - 36", size=26,
                                      h=0.64)
                    + [textbox(sl, 0.80, 4.20, 5.55, 0.46,
                               "Think: 4 %s 9 = 36" % X, size=21, bold=True,
                               color=CHALK, align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: AL.array(sl, 6.80, 3.45, 4, 9, dot=0.20,
                                         gap=0.07)
                    + [textbox(sl, 9.35, 3.45, 3.20, 1.00,
                               ["36 shared into", "4 rows: 9 in each"],
                               size=17, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "%s %s 4 = 9. What is the box?" % (BOX, DIV),
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Undoing divide with add or take away",
        "Students who choose A add 9 + 4, and students who choose B take 4 "
        "from 9. Division is undone by multiplication: the box was shared into "
        "4 rows of 9, so it is 4 x 9 = 36.",
        [
            "SAY:",
            "- A box divided by 4 equals 9. What is in the box?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the array of 36.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, "
            "sideways or down.",
            "COLD CALL: ask a non-volunteer who chose the right letter: "
            "How do you know? Then the class: Do you agree? Add one "
            "thing.",
            "",
            "TEACHER NOTES:",
            "D (32) is a times-fact slip: 4 x 8 instead of 4 x 9.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        AL.array(sl, 1.00, 2.50, 2, 8, dot=0.42, gap=0.14)
        textbox(sl, 6.60, 2.35, 5.80, 2.00,
                ["2 rows of 8 is 16.", "So the box is 16.",
                 "Check: 16 %s 2 = 8." % DIV],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 4.90, 11.40,
                        "To undo divide, multiply.", size=24, h=0.66)

    return reteach(
        prs, "Use Times to Undo Divide",
        "%s %s 2 = 8. The box was shared into 2 rows of 8." % (BOX, DIV),
        draw,
        [
            "SAY:",
            "- A box shared into 2 rows gives 8 in each row.",
            "- Put the rows back together: 2 rows of 8 is 16.",
            "- So the box is 16. Check: 16 divided by 2 is 8.",
            "",
            "DO:",
            "- Make 2 rows of 8 counters, then sweep them into one pile and count.",
            "- Try next: a box divided by 2 is 6. The box is 12.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_mild(sl, x, y, w, h):
    AL.array(sl, x + 0.10, y + 0.12, 2, 8, dot=0.16, gap=0.06)
    textbox(sl, x + 1.90, y, w - 1.90, 0.62,
            ["2 %s 8: 8 + 8 = 16" % X, "16 %s 2: half is 8" % DIV], size=14,
            bold=True, color=GREEN)
    textbox(sl, x, y + 0.80, w, 0.32, "Double to times. Halve to divide.",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER, wrap=False)


def _ex_family(sl, x, y, w, h):
    AL.array(sl, x + 0.10, y + 0.06, 3, 5, dot=0.18, gap=0.06)
    textbox(sl, x + 1.50, y, w - 1.50, 0.70,
            ["3 %s 5 = 15" % X, "15 %s 3 = 5" % DIV, "15 %s 5 = 3" % DIV],
            size=14, bold=True, color=GREEN)
    textbox(sl, x, y + 0.80, w, 0.32, "Share 15 into 3 rows, or rows of 5.",
            size=14, bold=True, color=CHALK, align=PP_ALIGN.CENTER, wrap=False)


def _ex_unknown(sl, x, y, w, h):
    AL.array(sl, x + 0.10, y + 0.02, 7, 4, dot=0.10, gap=0.03)
    textbox(sl, x + 0.80, y, w - 0.80, 1.05,
            ["%s %s 4 = 28" % (BOX, X), "Think: 28 %s 4 = ?" % DIV,
             "Finish it:  %s = ?" % BOX],
            size=15, bold=True, color=GREEN)


YOU_DO_PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, draw 2 rows.", "Next, double or halve.",
               "Then, write the answer."],
     "worked": _ex_mild,
     "questions": [("2 %s 6 = %s" % (X, BOX), "%s = 12" % BOX),
                   ("18 %s 2 = %s" % (DIV, BOX), "%s = 9" % BOX),
                   ("2 %s %s = 14" % (X, BOX), "%s = 7" % BOX)]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, draw the array.", "Next, share it into rows.",
               "Then, write two %s facts." % DIV],
     "worked": _ex_family, "q_size": 16,
     "questions": [("4 %s 3 = 12. Two %s facts?" % (X, DIV),
                    "12 %s 3 = 4,  12 %s 4 = 3" % (DIV, DIV)),
                   ("5 %s 10 = 50. Two %s facts?" % (X, DIV),
                    "50 %s 5 = 10,  50 %s 10 = 5" % (DIV, DIV)),
                   ("7 %s 4 = 28. Two %s facts?" % (X, DIV),
                    "28 %s 4 = 7,  28 %s 7 = 4" % (DIV, DIV))]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, say the fact family.", "Next, use the inverse.",
               "Then, check it."],
     "worked": _ex_unknown,
     "questions": [("%s %s 5 = 35" % (BOX, X), "%s = 7" % BOX),
                   ("9 %s %s = 54" % (X, BOX), "%s = 6" % BOX),
                   ("%s %s 4 = 8" % (BOX, DIV), "%s = 32" % BOX)]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Times and Divide", YOU_DO_PARTS,
        top_line="Work in your grid book. Start with Part 1. Choose your model: array, counters or skip counting.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Each part has its own example. Draw the array if it helps.",
            "- Part 3: turn the missing number into the other fact in its family.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides.",
            "- Counters on the tables for anyone who needs to build the array.",
            "- Print the Enabling Scaffold for anyone who needs the arrays drawn.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same",
            "order. Reveal each answer when most of the room has it.",
            "Part 1: (a) 12  (b) 9  (c) 7.",
            "Part 2: (d) 12 / 3 = 4 and 12 / 4 = 3  (e) 50 / 5 = 10 and",
            "50 / 10 = 5  (f) 28 / 4 = 7 and 28 / 7 = 4.",
            "Part 3: (g) 7  (h) 6  (i) 32.",
            "The Part 3 example is half-finished on purpose: finish it together",
            "(28 divided by 4 is 7, so the box is 7).",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (i) answered as 2. Those students divided 8 by 4; the box is the",
            "  whole, so multiply: 4 x 8.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.50, "240 %s 20 = %s" % (DIV, BOX), size=26, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, x, y + 0.50, w, 0.40, "Think: 20 %s %s = 240" % (X, BOX), size=19,
            bold=True, color=RED, align=PP_ALIGN.CENTER)
    AL.equal_bars(sl, x + 0.30, y + 1.04, 4.00,
                  [(200, 40, "20 %s 10 = 200" % X, "20 %s 2" % X)], h=0.46,
                  size=15, total="240")
    textbox(sl, x, y + 1.66, w, 0.40, "10 + 2 = 12 groups of 20", size=17,
            bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    textbox(sl, x, y + 2.12, w, 0.46, "%s = 12" % BOX, size=24, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, turn the %s into a %s." % (DIV, X),
         "Next, build up the big number.", "Then, check your answer."],
        _ex_extension,
        [
            ("17 %s %s = 68" % (X, BOX), "%s = 4:  17, 34, 51, 68" % BOX),
            ("3 %s 4 = %s %s 2" % (X, BOX, X), "%s = 6, because 6 %s 2 = 12"
             % (BOX, X)),
            ("A farmer plants 96 seeds in rows of 8. Then she plants 5 more rows "
             "of 8. How many rows are there now?",
             "96 %s 8 = 12 rows.  12 + 5 = 17 rows." % DIV),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Bigger numbers, same move: turn the divide into a times.",
            "- Build the big number up from facts you know.",
            "",
            "DO:",
            "- Print the Extension sheet for anyone who wants more room.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 4. (k) 6 - both sides are 12. (l) 17 rows.",
            "This is the Level 5 descriptor VC2M5A02. In (k), 4 is 2 x 2, so",
            "3 x 4 = 3 x 2 x 2 = 6 x 2.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who write 12. The box is a factor, not the",
            "  answer - read = as is the same as.",
        ],
        blurb="Level 5: bigger numbers",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Algebra: Multiplication and Division Undo Each Other",
    header_notes=[
        "SAY:",
        "- On Monday adding and taking away undid each other.",
        "- Today: times and divide undo each other too.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 3 of 4. The biggest step of the week. Have",
        "counters out, about 40 per pair.",
        "",
        "PRIOR KNOWLEDGE: skip counting in 2s, 3s, 4s, 5s and 10s, and the twos",
        "facts. Students without these use counters and the Part 1 scaffold.",
    ],
    review_focus="Quarter, Half and Three-Quarter Turns and Right Angles",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Angles.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Week 1 angles unit. Keep it brisk.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: How Many Eggs?",
    launch_materials="Counters, about 40 per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes.",
        "",
        "DO:",
        "- An empty egg carton or a 2 by 6 tray of counters helps.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 3)),
    intention="We are learning to use times facts to find divide facts and "
              "missing numbers.",
    criteria=["I can double and halve to find twos facts.",
              "I can write the fact family for an array.",
              "I can find a missing number with the inverse."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is twos facts, in reach for everyone. The second",
        "is the fact family. The third is the new move.",
    ],
    word_a="Array",
    word_b="Fact family",
    mini_a=mini_array,
    mini_b=mini_family,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_array,
    vocab_b=vocab_family,
    explore_title="Multiplication and Division Undo Each Other",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Practice sheet has the same questions as the first Your Turn",
        "  slide, with the arrays drawn and room to work. Print it only if your",
        "  class needs paper. Click the link to open it.",
        "- Print the Enabling Scaffold for students who need the arrays drawn.",
        "- Keep counters on the tables.",
    ],
    i_do=[i_do_1, i_do_2, i_do_3],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Write the fact family for 6 %s 4 = 24." % X,
                    "Mia says %s %s 7 = 63, so %s = 56. Find her mistake and fix "
                    "it." % (BOX, X, BOX)),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 2 needs a check with the inverse.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 4 x 6 = 24, 24 divided by 6 = 4, 24 divided by 4 = 6.",
        "Mia took 7 away from 63. Times is undone by divide: 63 divided by 7",
        "= 9, so the box is 9.",
        "",
        "WATCH FOR:",
        "- Division facts written with the 24 last (6 divided by 24). Those",
        "  students need the hinge 1 idea again in Session 4.",
    ],
    reflect_criteria=["I can double and halve to find twos facts.",
                      "I can write the fact family for an array.",
                      "I can find a missing number with the inverse."],
    reflect_question="Turn and talk: how does times help you divide?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner how a times fact helps you divide.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: they are in the same family, so one undoes the other.",
        "Tomorrow we use all of this week's moves to solve problems.",
    ],
)
