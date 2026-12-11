"""Years 5-6 Number Fluency halves for 'Introduction to Slides & Fluency'.

Upper years: the same two margins as Years 3-4, but the maths is formula and
algorithm based - four-digit and decimal column methods, long multiplication,
short division with remainders. In an equation a number may share a box (up to
2 digits a box) so larger equations fit; in an algorithm it is still 1 digit per
box so the place-value columns line up. The Daily Review halves are the shared
ones in build_catch_intro_slides_fluency.py.
"""

import _catch_frames as F
import _catch_lib as L
import _intro_lib as I
from _intro_common import (
    HDR, RED, SPEEDY, SQ, check, fluency_div, margins, sets, speedy_quiz,
    speedy_setup, facts_steps, tips_slide,
)
from _intro_fl_34 import photo_step_4, photo_steps_123, set_up_page
from _intro_lib import cells, note_block

LEVEL = "Years 5-6"
OUT_NAME = "Introduction to Slides & Fluency (Years 5-6).pptx"
MIDDLE = True

FLUENCY_LABEL = {
    1: "Addition: equations in boxes", 2: "Subtraction: the column algorithm",
    3: "Multiplication: facts and the algorithm", 4: "Division: facts and short division",
    5: SPEEDY + " (timed)", 6: "Addition: renaming, 4 digits",
    7: "Subtraction: renaming twice", 8: "Multiplication: long multiplication",
    9: "Division: remainders", 10: SPEEDY + " (timed)",
}

CONTENTS_FLUENCY = {
    1: "Addition: rule margins, title, numbers in boxes",
    2: "Subtraction: Th H T O algorithm",
    3: "Multiplication: facts, algorithm, neat-book tips",
    4: "Division: facts, short division",
    5: SPEEDY + ": set out, timed 30",
    6: "Addition: renaming, 4 digits and decimals",
    7: "Subtraction: renaming twice, across zeros",
    8: "Multiplication: long multiplication",
    9: "Division: short division with remainders",
    10: SPEEDY + ": multiplication to 12 x 12, timed 30",
}

ROUTINE_2 = ("1000 − 250 =", "750", "count back 250 from 1000.")
ROUTINE_6 = ("25 × 4 =", "100", "4 quarters of 100: 25, 50, 75, 100.")
TIPS_BOXES = ("Boxes:", "1 digit per box in an algorithm, up to 2 in an equation.")


def eq(row, col, tokens, size=None):
    """An equation: each number or sign in its own box. A number of 3 or more
    digits takes 2 boxes (up to 2 digits a box) so long equations fit."""
    items = []
    for tok in tokens:
        span = 1 if len(tok) <= 2 else 2
        opts = {"span": span}
        if size:
            opts["size"] = size
        items.append(("t", row, col, tok, opts))
        col += span
    return items, col


def eq_items(row, col, tokens):
    return eq(row, col, tokens)[0]


def hinge_sample(prs):
    """Upper-years hinge sample: 1000 - 4 on a number line."""
    def draw(sl):
        for i, text in enumerate(("1004", "996", "960", "6")):
            I.bar(sl, 1.05 + i * 2.95, 2.55, 2.55, 1.05, "%s   %s" % ("ABCD"[i], text),
                  I.OPTION_FILLS[i], size=30)

        def answer():
            out = [I.ring(sl, 3.90, 2.45, 2.75, 1.25),
                   L.textbox(sl, 1.05, 3.70, 11.3, 0.60,
                             "B. 1000 take away 4 is 996.", size=26, bold=True,
                             color=L.GREEN)]
            line = L.number_line(sl, 1.60, 5.30, 8.00,
                                 ["996", "997", "998", "999", "1000"],
                                 jumps=[(4, 0, "− 4")], label_size=20)
            return out + line["line"] + [s for jump in line["jumps"] for s in jump]
        return [L.capture(sl, answer)]

    F.hinge(prs, "Hinge: 1000 − 4 = ?",
            "Write the letter on your whiteboard. Wait for Show me.", draw,
            "Common mistake: A (1004)",
            "Adding instead of taking away. Read the sign before you start.",
            note_block(
                ["This is a hinge question. Everyone answers, then I decide what we do next.",
                 "Write the letter. Write it... Chin it... Show me.",
                 "Cold call: How do you know it is B?",
                 "CFU CHECKPOINT: 80%+ B -> move on. Many A -> point at the minus sign,",
                 "re-ask 1000 - 3 on boards before moving on."],
                clicks=["the answer B, 996, with a jump back 4 on the number line."],
                count=False))


def your_turn_sample(prs):
    F.you_do_one_slide(
        prs, "Your Turn: Multiplication",
        "First, read the question.   Next, look at the worked example.   "
        "Then, set it out in your grid book.",
        {"label": "Mild - Enabler", "questions": [("6 × 7", "42"), ("8 × 9", "72"),
                                                  ("12 × 4", "48")]},
        {"label": "Warm - Core", "ex_h": 1.35,
         "worked": lambda sl, x, y, w, h: L.textbox(
             sl, x, y, w, h, ["23 × 14:  23 × 4 = 92", "23 × 10 = 230",
                              "92 + 230 = 322"], size=16, bold=True),
         "questions": [("34 × 12", "408"), ("25 × 16", "400"), ("42 × 13", "546"),
                       ("24 boxes of 15 pencils. How many pencils?", "360 pencils")]},
        {"label": "Spicy - Extension",
         "questions": [("125 × 24", "3000"), ("? × 12 = 144", "12")]},
        note_block(["Practice using the slide. Choose your table.",
                    "Do one or two questions in your grid book.",
                    "Cold call: Which table did you choose? Why?"],
                   clicks=[(1, 9, "the answers - Enabler, then Core, then Extension.")],
                   count=False),
        icon_name="gridbook")


SAMPLE_9 = dict(
    li="We are learning to set out short division with remainders.",
    sc=["write one digit in each box of the algorithm.",
        "rename what is left over into the next column.",
        "explain what the remainder means."],
    moves=[("Short division", "done"), ("Remainders", "today"),
           ("Remainders as decimals", "coming")],
    exit=["144 ÷ 12 =", "Find the mistake and fix it: 4.5 + 2.7 = 6.12"],
    answers=["12", "4.5 + 2.7 = 7.2"],
    exit_clicks=["Question 1: 12.", "Question 2: 4.5 + 2.7 = 7.2, not 6.12 - line up "
                 "the decimal points."],
)


def find_mistakes_base():
    return ([("v", 1), ("v", 8), ("v", 9),
             ("t", 0, 1, "Addition", {"span": 7, "align": "l", "size": 20}),
             ("h", 1, 1, 7), ("t", 3, 0, "Q1", SQ)] + cells(3, 2, "3456") +
            [("t", 4, 1, "+")] + cells(4, 2, "218") + [("h", 5, 1, 5)] +
            cells(5, 2, "5636") + [("t", 6, 0, "Q2", SQ)] +
            eq_items(6, 1, ["25", "+", "75", "=", "100"]))


FIND_MISTAKES = [
    ("Fix 1", "No date in the margin.", [("h", 1, 0, 0, L.RED, 5)]),
    ("Fix 2", "218 is not lined up. Ones go under ones.", [("h", 5, 2, 4, L.RED, 5)]),
    ("Fix 3", "Q2 is straight under Q1. Skip a row.", [("h", 6, 0, 1, L.RED, 5)]),
    ("Fix 4", "The answers are not boxed.", [("h", 6, 2, 5, L.RED, 5),
                                             ("h", 7, 5, 6, L.RED, 5)]),
]
FIND_MISTAKES_CLICKS = ["no date in the margin.",
                        "218 is in the wrong columns - so 5636 is wrong (it is 3674).",
                        "no skipped row between Q1 and Q2.", "answers not boxed."]

TH = [("t", 1, 2, "Th", HDR), ("t", 1, 3, "H", HDR), ("t", 1, 4, "T", HDR),
      ("t", 1, 5, "O", HDR)]


# ======================================================================================
# Number Fluency halves
# ======================================================================================

def fluency_1(prs):
    fluency_div(prs, "Addition")
    photo_steps_123(prs)
    q1, c = eq(2, 1, ["25", "+", "75", "="])
    q2, c2 = eq(4, 1, ["250", "+", "50", "="])
    I.model_slide(prs, "Numbers in boxes", [
        ("Q1", "Q1 goes in the margin. In an equation, up to 2 digits in a box.",
         [("t", 2, 0, "Q1", SQ)] + q1),
        ("Answer", "100 has 3 digits, so it shares 2 boxes.", eq_items(2, c, ["100"])),
        ("Box it", "Draw a box around your answer.", [("box", 2, c, c + 1)]),
        ("Skip", "Skip a row. Then write Q2.",
         [("t", 4, 0, "Q2", SQ)] + q2 + eq_items(4, c2, ["300"])
         + [("box", 4, c2, c2 + 1)]),
    ], note_block(
        ["Watch how I write an equation. Each number or sign gets its own box.",
         "Big numbers can share a box - up to 2 digits in one box - so the equation fits.",
         "In an algorithm it is still 1 digit per box. I box the answer and skip a row."],
        clicks=["Q1 in the margin, 25 + 75 =, each 2-digit number in one box.",
                "the answer 100 across 2 boxes.", "box the answer.",
                "skip a row, Q2: 250 + 50 = 300, boxed."]),
        base=margins("Addition"))
    I.choose3(prs, "Addition", sets(
        [("250 + 750", "1000"), ("400 + 600", "1000"), ("3500 + 500", "4000")],
        [("1250 + 750", "2000"), ("2600 + 1400", "4000"), ("4750 + 250", "5000")],
        [("3.5 + 1.5", "5"), ("2.25 + 0.75", "3"), ("1.6 + 2.4", "4")]), note_block(
            ["Choose 3 questions. You can pick from Mild, Warm or Spicy.",
             "Set them out like I did: Q number in the margin, numbers in boxes, skip a row."],
            do=["Circulate. Check margins, neat boxes and skipped rows before answers."],
            clicks=[(1, 9, "the answers, one at a time - students tick or fix as each appears.")],
            teacher=["Day 1 runs long (ruling takes time). If short of time, do one",
                     "question today and finish the other two tomorrow."]),
        size=21)
    photo_step_4(prs)


def fluency_2(prs):
    fluency_div(prs, "Subtraction")
    set_up_page(prs, "Subtraction")
    I.model_slide(prs, "The subtraction algorithm", [
        ("Step 1", "Th H T O. Write 5786 − 2354. Rule a line.",
         TH + [("t", 3, 0, "Q1", SQ)] + cells(3, 2, "5786") + [("t", 4, 1, "−")]
         + cells(4, 2, "2354") + [("h", 5, 1, 5)]),
        ("Ones", "6 − 4 = 2 ones.", [("t", 5, 5, "2")]),
        ("Tens", "8 − 5 = 3 tens.", [("t", 5, 4, "3")]),
        ("Hundreds", "7 − 3 = 4 hundreds.", [("t", 5, 3, "4")]),
        ("Th", "5 − 2 = 3 thousands.", [("t", 5, 2, "3")]),
        ("Box it", "5786 − 2354 = 3432. Box it.", [("box", 5, 2, 5)]),
    ], note_block(
        ["The algorithm: every digit under its place-value heading, 1 digit per box.",
         "We always start with the ones and work left."],
        clicks=["write the headings, 5786, minus 2354, rule a line.", "ones: 6 - 4 = 2.",
                "tens: 8 - 5 = 3.", "hundreds: 7 - 3 = 4.", "thousands: 5 - 2 = 3.",
                "3432, boxed."]), base=margins("Subtraction"))
    I.choose3(prs, "Subtraction", sets(
        [("100 − 35", "65"), ("1000 − 250", "750"), ("500 − 125", "375")],
        [("6857 − 3425", "3432"), ("9768 − 4352", "5416"), ("7594 − 2361", "5233")],
        [("7.6 − 2.3", "5.3"), ("9.85 − 4.42", "5.43"), ("8.75 − 3.5", "5.25")]),
        note_block(
            ["Choose 3. Warm and Spicy use the algorithm. Line up the decimal points."],
            do=["Circulate. Look for digits under their headings and decimal points lined up."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3. Use the algorithm for Warm and Spicy.", size=21)


def fluency_3(prs):
    fluency_div(prs, "Multiplication")
    q1, c = eq(2, 1, ["7", "×", "8", "="])
    I.model_slide(prs, "Facts and the algorithm", [
        ("Q1", "A fact: 7 × 8 = 56. 56 can share one box.",
         [("t", 2, 0, "Q1", SQ)] + q1 + eq_items(2, c, ["56"])),
        ("Box it", "Box the answer.", [("box", 2, c, c)]),
        ("Q2", "Write 312, then × 3 under the ones. Rule a line.",
         [("t", 4, 0, "Q2", SQ)] + cells(4, 2, "312") +
         [("t", 5, 1, "×"), ("t", 5, 4, "3"), ("h", 6, 1, 4)]),
        ("Ones", "2 × 3 = 6 ones.", [("t", 6, 4, "6")]),
        ("Tens", "1 ten × 3 = 3 tens.", [("t", 6, 3, "3")]),
        ("Hundreds", "3 hundreds × 3 = 9 hundreds. Box 936.",
         [("t", 6, 2, "9"), ("box", 6, 2, 4)]),
    ], note_block(
        ["Facts go in boxes - a 2-digit answer can share one box.",
         "The algorithm is 1 digit per box. Start with the ones."],
        clicks=["Q1: 7 x 8 = 56.", "box the answer.",
                "Q2: 312 with times 3 under the ones, rule a line.",
                "ones: 2 x 3 = 6.", "tens: 1 x 3 = 3 tens.",
                "hundreds: 3 x 3 = 9 hundreds. 936, boxed."]),
        base=margins("Multiplication"))
    tips_slide(prs, TIPS_BOXES)
    I.choose3(prs, "Multiplication", sets(
        [("6 × 7", "42"), ("8 × 9", "72"), ("12 × 4", "48")],
        [("213 × 3", "639"), ("1324 × 2", "2648"), ("4102 × 2", "8204")],
        [("2314 × 3", "6942"), ("1243 × 3", "3729"), ("3122 × 4", "12488")]),
        note_block(
            ["Choose 3. Warm and Spicy use the algorithm. Rename when you need to."],
            do=["Circulate. Check the multiplier sits under the ones column."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3. Use the algorithm for Warm and Spicy.", size=22)


def fluency_4(prs):
    fluency_div(prs, "Division")
    q1, c = eq(2, 1, ["72", "÷", "8", "="])
    I.model_slide(prs, "Facts and short division", [
        ("Q1", "A fact: 72 ÷ 8 = 9. 72 can share one box.",
         [("t", 2, 0, "Q1", SQ)] + q1 + eq_items(2, c, ["9"])),
        ("Box it", "Box the answer.", [("box", 2, c, c)]),
        ("Q2", "Short division: 936 goes inside. 3 goes outside.",
         [("t", 5, 0, "Q2", SQ), ("t", 5, 1, "3")] + cells(5, 2, "936") +
         [("vs", 2, 5, 5), ("h", 5, 2, 4)]),
        ("Hundreds", "9 hundreds ÷ 3 = 3 hundreds. Write 3 above the 9.",
         [("t", 4, 2, "3")]),
        ("Tens", "3 tens ÷ 3 = 1 ten.", [("t", 4, 3, "1")]),
        ("Ones", "6 ones ÷ 3 = 2. Box 312.", [("t", 4, 4, "2"), ("box", 4, 2, 4)]),
    ], note_block(
        ["Division facts go in boxes too.",
         "Short division: the number we share goes inside, 1 digit per box."],
        clicks=["Q1: 72 divided by 8 = 9.", "box the answer.",
                "Q2: 936 inside, 3 outside, draw the bracket.",
                "hundreds: 9 shared by 3 is 3.", "tens: 3 shared by 3 is 1.",
                "ones: 6 shared by 3 is 2. 312, boxed."]),
        base=margins("Division"))
    I.choose3(prs, "Division", sets(
        [("56 ÷ 7", "8"), ("81 ÷ 9", "9"), ("144 ÷ 12", "12")],
        [("848 ÷ 4", "212"), ("693 ÷ 3", "231"), ("966 ÷ 3", "322")],
        [("1284 ÷ 4", "321"), ("2468 ÷ 2", "1234"), ("3696 ÷ 3", "1232")]),
        note_block(
            ["Choose 3. Warm and Spicy use short division, like Q2."],
            do=["Circulate. Check the number being shared is inside the bracket."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3. Use short division for Warm and Spicy.", size=22)



WEEK1_FACTS = [
    ("65 + 35", "100"), ("48 + 52", "100"), ("100 − 27", "73"), ("100 − 64", "36"),
    ("250 + 750", "1000"), ("1000 − 400", "600"), ("1000 − 350", "650"),
    ("0.4 + 0.6", "1"), ("0.75 + 0.25", "1"), ("1 − 0.3", "0.7"),
    ("25 + 25", "50"), ("45 + 45", "90"), ("150 + 150", "300"), ("2.5 + 2.5", "5"),
    ("120 − 60", "60"), ("36 + 64", "100"), ("81 + 19", "100"), ("600 + 400", "1000"),
    ("1000 − 125", "875"), ("0.2 + 0.8", "1"),
    ("75 + 75", "150"), ("35 + 35", "70"), ("1 − 0.45", "0.55"), ("500 − 250", "250"),
    ("99 + 1", "100"), ("999 + 1", "1000"), ("1000 − 1", "999"), ("0.5 + 0.5", "1"),
    ("13 + 87", "100"), ("1000 − 750", "250"),
]

TIMES = [(6, 7), (8, 9), (12, 12), (7, 8), (9, 6), (11, 12), (6, 8), (7, 7), (12, 9),
         (8, 8), (9, 9), (7, 12), (6, 6), (11, 11), (4, 12), (9, 7), (8, 6), (12, 6),
         (7, 9), (11, 8), (9, 8), (12, 7), (6, 9), (8, 12), (7, 6), (12, 11), (9, 12),
         (8, 7), (6, 12), (12, 8)]
WEEK2_FACTS = [("%d × %d" % (a, b), str(a * b)) for a, b in TIMES]


def fluency_5(prs):
    fluency_div(prs, SPEEDY, ["- %s is different. It is timed." % SPEEDY])
    speedy_setup(prs, SPEEDY + ": Setting out", True, facts_steps(WEEK1_FACTS))
    speedy_quiz(prs, SPEEDY + ": Addition & Subtraction", WEEK1_FACTS,
                "addition and subtraction facts", [
                    "Years 5-6 odd-week facts: friends of 100 and 1000, decimals that make",
                    "1, and doubles. This is the baseline for the next odd week.",
                    "The first time runs past 5 minutes with the set-out - expected."])


def fluency_6(prs):
    fluency_div(prs, "Addition")
    set_up_page(prs, "Addition", check_first=True)
    I.model_slide(prs, "Addition with renaming", [
        ("Step 1", "Th H T O. Write 3456 + 2387. Rule a line.",
         TH + [("t", 3, 0, "Q1", SQ)] + cells(3, 2, "3456") + [("t", 4, 1, "+")]
         + cells(4, 2, "2387") + [("h", 5, 1, 5)]),
        ("Ones", "6 + 7 = 13. Write 3, rename 1 ten.",
         [("t", 5, 5, "3"), ("t", 3, 4, "1", {"small": True})]),
        ("Tens", "5 + 8 + 1 = 14 tens. Write 4, rename 1 hundred.",
         [("t", 5, 4, "4"), ("t", 3, 3, "1", {"small": True})]),
        ("Hundreds", "4 + 3 + 1 = 8 hundreds.", [("t", 5, 3, "8")]),
        ("Box it", "3 + 2 = 5 thousands. 5843. Box it.",
         [("t", 5, 2, "5"), ("box", 5, 2, 5)]),
    ], note_block(
        ["Same algorithm, more places. Rename whenever a column makes 10 or more.",
         "We say rename, not carry."],
        clicks=["headings, 3456 plus 2387, rule a line.",
                "ones: 13 - write 3, small 1 above the tens.",
                "tens: 5 + 8 + 1 = 14 - write 4, small 1 above the hundreds.",
                "hundreds: 4 + 3 + 1 = 8.", "thousands: 5. 5843, boxed."]),
        base=margins("Addition"))
    I.choose3(prs, "Addition", sets(
        [("2345 + 1234", "3579"), ("4512 + 3205", "7717"), ("6031 + 2648", "8679")],
        [("4567 + 2385", "6952"), ("3678 + 1457", "5135"), ("5286 + 2749", "8035")],
        [("4.56 + 2.78", "7.34"), ("12.65 + 7.48", "20.13"), ("23.7 + 18.65", "42.35")]),
        note_block(
            ["Choose 3. Use the algorithm. For decimals, line up the decimal points first."],
            do=["Circulate. Look for the small renamed digits and lined-up decimal points."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3. Use the algorithm. Line up the decimal points.", size=20)


def fluency_7(prs):
    fluency_div(prs, "Subtraction")
    I.model_slide(prs, "Renaming twice", [
        ("Step 1", "Th H T O. Write 4352 − 1728. Rule a line.",
         TH + [("t", 3, 0, "Q1", SQ)] + cells(3, 2, "4352") + [("t", 4, 1, "−")]
         + cells(4, 2, "1728") + [("h", 5, 1, 5)]),
        ("Rename", "2 − 8? Rename 1 ten: 4 tens and 12 ones.",
         [("x", 3, 4), ("t", 3, 4, "4", {"small": True}),
          ("x", 3, 5), ("t", 3, 5, "12", {"small": True})]),
        ("Ones", "12 − 8 = 4. Tens: 4 − 2 = 2.", [("t", 5, 5, "4"), ("t", 5, 4, "2")]),
        ("Rename", "3 − 7? Rename 1 thousand: 3 thousands, 13 hundreds.",
         [("x", 3, 2), ("t", 3, 2, "3", {"small": True}),
          ("x", 3, 3), ("t", 3, 3, "13", {"small": True})]),
        ("Hundreds", "13 − 7 = 6 hundreds.", [("t", 5, 3, "6")]),
        ("Box it", "3 − 1 = 2 thousands. 2624. Box it.",
         [("t", 5, 2, "2"), ("box", 5, 2, 5)]),
    ], note_block(
        ["Sometimes we rename more than once. Work one column at a time, ones first."],
        clicks=["headings, 4352 minus 1728, rule a line.",
                "rename 1 ten as 10 ones: 4 tens, 12 ones.",
                "ones 12 - 8 = 4, tens 4 - 2 = 2.",
                "rename 1 thousand as 10 hundreds: 3 thousands, 13 hundreds.",
                "hundreds: 13 - 7 = 6.", "thousands: 3 - 1 = 2. 2624, boxed."]),
        base=margins("Subtraction"))
    I.choose3(prs, "Subtraction", sets(
        [("5678 − 2345", "3333"), ("8796 − 4532", "4264"), ("9874 − 6231", "3643")],
        [("6341 − 2517", "3824"), ("7254 − 3618", "3636"), ("8463 − 4729", "3734")],
        [("5000 − 1275", "3725"), ("7.25 − 3.48", "3.77"), ("10 − 3.64", "6.36")]),
        note_block(
            ["Choose 3. Use the algorithm. Rename as many times as you need.",
             "Spicy: 5000 renames across zeros. For 10 - 3.64 write 10 as 10.00."],
            do=["Circulate. Check each crossed-out digit has its new value above it."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3. Use the algorithm. Rename when you need to.", size=20)


def fluency_8(prs):
    fluency_div(prs, "Multiplication")
    I.model_slide(prs, "Long multiplication", [
        ("Step 1", "H T O. Write 34 × 26 in columns. Rule a line.",
         [("t", 1, 3, "H", HDR), ("t", 1, 4, "T", HDR), ("t", 1, 5, "O", HDR),
          ("t", 3, 0, "Q1", SQ)] + cells(3, 4, "34") + [("t", 4, 2, "×")]
         + cells(4, 4, "26") + [("h", 5, 2, 5)]),
        ("× 6", "4 × 6 = 24. Write 4, rename 2 tens.",
         [("t", 5, 5, "4"), ("t", 3, 4, "2", {"small": True})]),
        ("× 6", "3 tens × 6 = 18 tens, + 2 = 20 tens. Write 20.", cells(5, 3, "20")),
        ("× 20", "Now × 20. Write a zero in the ones first.", [("t", 6, 5, "0")]),
        ("× 20", "34 × 2 = 68. Write 68 in front of the zero.", cells(6, 3, "68")),
        ("Add", "Rule a line. 204 + 680 = 884. Box it.",
         [("h", 7, 2, 5)] + cells(7, 3, "884") + [("box", 7, 3, 5)]),
    ], note_block(
        ["Long multiplication: multiply by the ones, then by the tens, then add.",
         "When we multiply by the tens, the zero holds the ones place."],
        clicks=["headings, 34 times 26, rule a line.",
                "4 x 6 = 24: write 4, rename 2 tens.",
                "3 x 6 = 18 tens, plus 2 = 20 tens: row one is 204.",
                "times 20: write the zero in the ones.",
                "34 x 2 = 68: row two is 680.", "add the rows: 884, boxed."]),
        base=margins("Multiplication"))
    I.choose3(prs, "Multiplication", sets(
        [("23 × 4", "92"), ("45 × 3", "135"), ("52 × 6", "312")],
        [("23 × 14", "322"), ("35 × 12", "420"), ("41 × 23", "943")],
        [("125 × 12", "1500"), ("234 × 15", "3510"), ("318 × 24", "7632")]),
        note_block(
            ["Choose 3. Warm and Spicy use long multiplication. Zero first for the tens row."],
            do=["Circulate. Check the zero in the ones before the tens row."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3. Use long multiplication for Warm and Spicy.", size=22)


def fluency_9(prs):
    fluency_div(prs, "Division")
    I.model_slide(prs, "Short division with remainders", [
        ("Step 1", "H T O. 857 inside, 4 outside.",
         [("t", 1, 2, "H", HDR), ("t", 1, 3, "T", HDR), ("t", 1, 4, "O", HDR),
          ("t", 3, 0, "Q1", SQ), ("t", 3, 1, "4")] + cells(3, 2, "857") +
         [("vs", 2, 3, 3), ("h", 3, 2, 5)]),
        ("Hundreds", "8 hundreds ÷ 4 = 2 hundreds.", [("t", 2, 2, "2")]),
        ("Tens", "5 tens ÷ 4 = 1 ten, 1 left. Rename it before the 7.",
         [("t", 2, 3, "1"), ("t", 3, 4, "1", {"corner": True})]),
        ("Ones", "17 ones ÷ 4 = 4, and 1 left over.", [("t", 2, 4, "4")]),
        ("r 1", "1 is left over: the remainder. Box 214 r 1.",
         [("t", 2, 5, "r1", {"span": 1, "size": 15}), ("box", 2, 2, 5)]),
    ], note_block(
        ["Sometimes the last column does not share evenly. What is left is the remainder.",
         "It must be smaller than the number we share by."],
        clicks=["857 inside, 4 outside, draw the bracket.",
                "hundreds: 8 shared by 4 is 2.",
                "tens: 5 shared by 4 is 1, 1 ten left - rename it as 10 ones.",
                "ones: 17 shared by 4 is 4, 1 left over.",
                "remainder 1: 214 r 1, boxed."]),
        base=margins("Division"))
    I.choose3(prs, "Division", sets(
        [("846 ÷ 2", "423"), ("936 ÷ 3", "312"), ("488 ÷ 4", "122")],
        [("735 ÷ 6", "122 r 3"), ("917 ÷ 4", "229 r 1"), ("538 ÷ 5", "107 r 3")],
        [("1245 ÷ 6", "207 r 3"), ("2538 ÷ 4", "634 r 2"), ("4017 ÷ 3", "1339")]),
        note_block(
            ["Choose 3. Use short division. Write any remainder as r and the number."],
            do=["Circulate. Check each remainder is smaller than the number outside."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3. Use short division. Show any remainder.", size=21)


def fluency_10(prs):
    fluency_div(prs, SPEEDY, ["- %s again. This week: multiplication facts to 12 x 12."
                              % SPEEDY])
    speedy_setup(prs, SPEEDY + ": Get ready", False, facts_steps(WEEK2_FACTS))
    speedy_quiz(prs, SPEEDY + ": Multiplication", WEEK2_FACTS,
                "multiplication facts to 12 x 12", [
                    "This is the multiplication baseline: compare with the next even-week "
                    "%s." % SPEEDY,
                    "Grid-book flick while they work: check 5 books for margins, date,",
                    "neat boxes and a rule-off."])


for _q, _a in WEEK1_FACTS + WEEK2_FACTS:
    check(_q, _a)
