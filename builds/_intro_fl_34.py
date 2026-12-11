"""Years 3-4 Number Fluency halves for 'Introduction to Slides & Fluency'.

Two margins (left and middle), one digit per box, written methods in columns
with renaming. The Daily Review halves live in build_catch_intro_slides_fluency.py
and are the same at every level.
"""

import _catch_frames as F
import _catch_lib as L
import _intro_lib as I
from _intro_common import (
    HDR, SPEEDY, SQ, check, fluency_div, margins, sets, speedy_quiz, speedy_setup,
    facts_steps, tips_slide,
)
from _intro_lib import cells, note_block

LEVEL = "Years 3-4"
OUT_NAME = "Introduction to Slides & Fluency.pptx"
MIDDLE = True

FLUENCY_LABEL = {
    1: "Addition: setting out your book", 2: "Subtraction: columns",
    3: "Multiplication: facts and columns", 4: "Division: facts and short division",
    5: SPEEDY + " (timed)", 6: "Addition: renaming in columns",
    7: "Subtraction: renaming in columns", 8: "Multiplication: renaming in columns",
    9: "Division: renaming", 10: SPEEDY + " (timed)",
}

CONTENTS_FLUENCY = {
    1: "Addition: rule margins, title, one digit per box",
    2: "Subtraction: set up, columns",
    3: "Multiplication: facts, columns, neat-book tips",
    4: "Division: facts, short division",
    5: SPEEDY + ": set out, timed 30",
    6: "Addition: renaming in columns",
    7: "Subtraction: renaming in columns",
    8: "Multiplication: renaming in columns",
    9: "Division: short division, renaming",
    10: SPEEDY + ": multiplication, timed 30",
}

# Maths samples used inside the (shared) Daily Review slides.
ROUTINE_2 = ("10 − 3 =", "7", "I counted back 3 from 10.")
ROUTINE_6 = ("6 + 7 =", "13", "double 6 is 12, and 1 more is 13.")
TIPS_BOXES = ("Boxes:", "Only 1 digit in a box.")


def your_turn_sample(prs):
    F.you_do_one_slide(
        prs, "Your Turn: Multiplication facts",
        "First, read the question.   Next, look at the worked example.   "
        "Then, write the answers in your grid book.",
        {"label": "Mild - Enabler", "questions": [("2 × 3", "6"), ("5 × 2", "10"),
                                                  ("10 × 3", "30")]},
        {"label": "Warm - Core", "ex_h": 1.35,
         "worked": lambda sl, x, y, w, h: L.textbox(
             sl, x, y, w, h, ["4 × 3 means 4 groups of 3.", "3, 6, 9, 12",
                              "4 × 3 = 12"], size=16, bold=True),
         "questions": [("4 × 5", "20"), ("3 × 6", "18"), ("6 × 4", "24"),
                       ("4 bags. 5 apples in each bag. How many apples?", "20 apples")]},
        {"label": "Spicy - Extension",
         "questions": [("12 × 3", "36"), ("? × 4 = 28", "7")]},
        note_block(["Practice using the slide. Choose your table.",
                    "Do one or two questions in your grid book.",
                    "Cold call: Which table did you choose? Why?"],
                   clicks=[(1, 9, "the answers - Enabler, then Core, then Extension.")],
                   count=False),
        icon_name="gridbook")


SAMPLE_9 = dict(
    li="We are learning to set out division in our grid book.",
    sc=["write one digit in each box.",
        "set out short division with the number inside.",
        "explain each step to a partner."],
    moves=[("Add in columns", "done"), ("Rename 10 ones as 1 ten", "today"),
           ("Check by subtracting", "coming")],
    exit=["20 ÷ 4 =", "Find the mistake and fix it: 7 + 5 = 13"],
    answers=["5", "7 + 5 = 12"],
    exit_clicks=["Question 1: 5.", "Question 2: 7 + 5 = 12, not 13."],
)


def find_mistakes_base():
    return ([("v", 1), ("v", 8), ("v", 9),
             ("t", 0, 1, "Addition", {"span": 7, "align": "l", "size": 20}),
             ("h", 1, 1, 7), ("t", 2, 0, "Q1", SQ), ("t", 2, 1, "12")] +
            cells(2, 2, "+5=17") + [("t", 3, 0, "Q2", SQ)] + cells(3, 1, "8+4=12"))


FIND_MISTAKES = [
    ("Fix 1", "No date in the margin.", [("h", 1, 0, 0, L.RED, 5)]),
    ("Fix 2", "12 is squashed into one box. One digit per box.",
     [("h", 3, 1, 1, L.RED, 5)]),
    ("Fix 3", "Q2 is straight under Q1. Skip a row.", [("h", 4, 0, 6, L.RED, 5)]),
    ("Fix 4", "The answers are not boxed.", [("h", 3, 5, 6, L.RED, 5)]),
]
FIND_MISTAKES_CLICKS = ["no date in the margin.", "two digits squashed in one box.",
                        "no skipped row between Q1 and Q2.", "answers not boxed."]


# ======================================================================================
# Number Fluency halves
# ======================================================================================

def photo_steps_123(prs):
    """The school's photos: left margin, middle margin, date and title."""
    I.photo_step(prs, "Step 1", "Rule a vertical margin 1 box in on the left.",
                 ["Rule this", "margin now."], "book_step1_margin.jpg", note_block(
                     ["Every fluency page starts the same way.",
                      "Find the first line, one box in from the left. Rule a margin down it.",
                      "Use your ruler and a red pen or pencil."],
                     do=["Model with a ruler on a book under the visualiser if you have one."],
                     clicks=["the action box - students rule the margin now."]))
    I.photo_step(prs, "Step 2", "Find the middle. Rule another margin, 1 box wide.",
                 ["Rule this", "margin now."], "book_step2_middle.jpg", note_block(
                     ["Now find the middle of your page.",
                      "Rule two lines, one box apart. That gives you a second margin.",
                      "Now your page has two halves to work in."],
                     clicks=["the action box - students rule the middle margin now."]))
    I.photo_step(prs, "Step 3",
                 "Write a title at the top. Date and Question Numbers go in the margin.",
                 ["Write today's date", "and the title:", "Addition"],
                 "book_step3_title.jpg", note_block(
                     ["The date goes in the margin at the top. The title goes next to it.",
                      "Today's title is Addition. Underline it with your ruler."],
                     clicks=["the action box - write the date and the title Addition."]))


def photo_step_4(prs):
    """The school's photo: rule off under your work."""
    I.photo_step(prs, "Step 4", "After finishing, rule off under your work for next session.",
                 ["Rule this", "line now."], "book_step4_ruleoff.jpg", note_block(
                     ["When you finish, rule a line under your work, from the margin to the middle margin.",
                      "Next session starts under that line."],
                     clicks=["the action box - students rule off now."]))


def fluency_1(prs):
    fluency_div(prs, "Addition")
    photo_steps_123(prs)
    I.model_slide(prs, "One digit in each box", [
        ("Q1", "Q1 goes in the margin. One number or sign in each box.",
         [("t", 2, 0, "Q1", SQ)] + cells(2, 1, "5+5=")),
        ("Answer", "10 has two digits, so it takes two boxes.", cells(2, 5, "10")),
        ("Box it", "Draw a box around your answer.", [("box", 2, 5, 6)]),
        ("Skip", "Skip a row. Then write Q2.",
         [("t", 4, 0, "Q2", SQ)] + cells(4, 1, "4+6=10") + [("box", 4, 5, 6)]),
    ], note_block(
        ["Watch how I write a question. One number or one sign in each box.",
         "The answer goes in boxes too, one digit each. Then I box it.",
         "I skip a row before the next question, so my work has room to breathe."],
        clicks=["Q1 in the margin, 5 + 5 = with one sign per box.",
                "the answer 10 - the 1 and the 0 each get a box.",
                "box the answer.",
                "skip a row, Q2: 4 + 6 = 10, boxed."]), base=margins("Addition"))
    I.choose3(prs, "Addition", sets(
        [("7 + 3", "10"), ("9 + 1", "10"), ("6 + 4", "10")],
        [("15 + 5", "20"), ("4 + 16", "20"), ("18 + 2", "20")],
        [("20 + 20", "40"), ("30 + 30", "60"), ("15 + 15", "30")]), note_block(
            ["Choose 3 questions. You can pick from Mild, Warm or Spicy.",
             "Set them out like I did: Q number in the margin, one digit per box, skip a row."],
            do=["Circulate. Check margins, one digit per box and skipped rows before answers."],
            clicks=[(1, 9, "the answers, one at a time - students tick or fix as each appears.")],
            teacher=["Day 1 runs long (ruling takes time). If short of time, do one",
                     "question today and finish the other two tomorrow."]))
    photo_step_4(prs)


def set_up_page(prs, title, check_first=False):
    steps = [
        ("Step 1", "Rule a margin 1 box in on the left." if not check_first else
         "Left margin, 1 box in.", [("v", 1)]),
        ("Step 2", "Find the middle. Rule a margin 1 box wide." if not check_first else
         "Middle margin, 1 box wide.", [("v", 8), ("v", 9)]),
        ("Step 3", "Date in the margin. Title at the top." if not check_first else
         "Date and title: %s." % title,
         [("t", 0, 0, "3/2", {"size": 10}),
          ("t", 0, 1, title, {"span": 7, "align": "l", "size": 20}),
          ("h", 1, 1, 7)]),
        ("Step 4", "Q numbers in the margin. Skip a row each time." if not check_first
         else "Q numbers in the margin. Skip a row.",
         [("t", 2, 0, "Q1", SQ), ("t", 4, 0, "Q2", SQ), ("t", 6, 0, "Q3", SQ)]),
    ]
    if check_first:
        notes = note_block(
            ["Set up your page by yourself first. Then check it against mine.",
             "Tick each step you got right."],
            do=["Give 60 seconds to set up before the first click."],
            clicks=["left margin.", "middle margin.", "date and title.",
                    "Q numbers, skipping a row."])
        name = "Check your set-up"
    else:
        notes = note_block(
            ["Set up your page with me, one step at a time.",
             "Do each step when it appears, then pens down and eyes up."],
            clicks=["rule the left margin.", "rule the middle margin.",
                    "date and the title %s, underlined." % title,
                    "Q numbers down the margin, skipping a row."])
        name = "Set up your page"
    I.model_slide(prs, name, steps, notes)


def fluency_2(prs):
    fluency_div(prs, "Subtraction")
    set_up_page(prs, "Subtraction")
    I.model_slide(prs, "Subtraction in columns", [
        ("Step 1", "Write 47. Tens and ones in their own boxes.",
         [("t", 2, 0, "Q1", SQ)] + cells(2, 2, "47")),
        ("Step 2", "Write − 23 underneath. Rule a line.",
         [("t", 3, 1, "−")] + cells(3, 2, "23") + [("h", 4, 1, 3)]),
        ("Ones", "7 − 3 = 4 ones.", [("t", 4, 3, "4")]),
        ("Tens", "4 tens − 2 tens = 2 tens.", [("t", 4, 2, "2")]),
        ("Box it", "47 − 23 = 24. Box it.", [("box", 4, 2, 3)]),
    ], note_block(
        ["For bigger numbers we stack them in columns. Tens under tens, ones under ones.",
         "We always start with the ones."],
        clicks=["write 47, one digit per box.", "write minus 23 under it and rule a line.",
                "ones: 7 take away 3 is 4.", "tens: 4 tens take away 2 tens is 2 tens.",
                "47 - 23 = 24, boxed."]), base=margins("Subtraction"))
    I.choose3(prs, "Subtraction", sets(
        [("10 − 3", "7"), ("12 − 2", "10"), ("15 − 5", "10")],
        [("58 − 31", "27"), ("69 − 45", "24"), ("86 − 52", "34")],
        [("365 − 142", "223"), ("478 − 253", "225"), ("596 − 372", "224")]), note_block(
            ["Choose 3. Warm and Spicy go in columns, like my model.",
             "Q number in the margin, one digit per box, skip a row, box the answer."],
            do=["Circulate. Look for tens lined up under tens before checking answers."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3 questions. Use columns for Warm and Spicy.")


def fluency_3(prs):
    fluency_div(prs, "Multiplication")
    I.model_slide(prs, "Multiplication in your book", [
        ("Q1", "A fact. One number or sign in each box.",
         [("t", 2, 0, "Q1", SQ)] + cells(2, 1, "3×4=12")),
        ("Box it", "Box the answer.", [("box", 2, 5, 6)]),
        ("Q2", "In columns: write 23. Write × 3 under the ones. Rule a line.",
         [("t", 4, 0, "Q2", SQ)] + cells(4, 2, "23") +
         [("t", 5, 1, "×"), ("t", 5, 3, "3"), ("h", 6, 1, 3)]),
        ("Ones", "3 × 3 = 9 ones.", [("t", 6, 3, "9")]),
        ("Tens", "2 tens × 3 = 6 tens. Box 69.", [("t", 6, 2, "6"), ("box", 6, 2, 3)]),
    ], note_block(
        ["Multiplication facts go in boxes, just like addition.",
         "Bigger numbers go in columns. Start with the ones."],
        clicks=["Q1: 3 x 4 = 12, one sign per box.", "box the answer.",
                "Q2: 23 with times 3 under the ones, rule a line.",
                "ones: 3 times 3 is 9.", "tens: 2 tens times 3 is 6 tens. 69, boxed."]),
        base=margins("Multiplication"))
    tips_slide(prs, TIPS_BOXES)
    I.choose3(prs, "Multiplication", sets(
        [("2 × 5", "10"), ("5 × 3", "15"), ("10 × 4", "40")],
        [("12 × 3", "36"), ("21 × 4", "84"), ("33 × 2", "66")],
        [("123 × 3", "369"), ("211 × 4", "844"), ("312 × 3", "936")]), note_block(
            ["Choose 3. Warm and Spicy go in columns. Start with the ones."],
            do=["Circulate. Check the times sign sits under the ones column."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3 questions. Use columns for Warm and Spicy.")


def fluency_4(prs):
    fluency_div(prs, "Division")
    I.model_slide(prs, "Division in your book", [
        ("Q1", "A fact. One number or sign in each box.",
         [("t", 2, 0, "Q1", SQ)] + cells(2, 1, "12÷3=4")),
        ("Box it", "Box the answer.", [("box", 2, 6, 6)]),
        ("Q2", "Short division: 84 goes inside. 4 goes outside.",
         [("t", 5, 0, "Q2", SQ), ("t", 5, 1, "4")] + cells(5, 2, "84") +
         [("vs", 2, 5, 5), ("h", 5, 2, 3)]),
        ("Tens", "8 tens ÷ 4 = 2 tens. Write 2 above the 8.", [("t", 4, 2, "2")]),
        ("Ones", "4 ones ÷ 4 = 1. Box 21.", [("t", 4, 3, "1"), ("box", 4, 2, 3)]),
    ], note_block(
        ["Division facts go in boxes too.",
         "For bigger numbers we use short division. The number we share goes inside."],
        clicks=["Q1: 12 divided by 3 = 4, one sign per box.", "box the answer.",
                "Q2: 84 inside, 4 outside, draw the bracket.",
                "tens: 8 tens shared by 4 is 2 tens - write it above the 8.",
                "ones: 4 ones shared by 4 is 1. 21, boxed."]),
        base=margins("Division"))
    I.choose3(prs, "Division", sets(
        [("10 ÷ 2", "5"), ("15 ÷ 5", "3"), ("20 ÷ 10", "2")],
        [("12 ÷ 3", "4"), ("24 ÷ 4", "6"), ("30 ÷ 6", "5")],
        [("69 ÷ 3", "23"), ("96 ÷ 3", "32"), ("88 ÷ 4", "22")]), note_block(
            ["Choose 3. Spicy uses short division, like Q2."],
            do=["Circulate. Check the number being shared is inside the bracket."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3 questions. Use short division for Spicy.")



WEEK1_FACTS = [
    ("7 + 3", "10"), ("4 + 6", "10"), ("10 − 2", "8"), ("10 − 5", "5"), ("8 + 2", "10"),
    ("6 + 6", "12"), ("9 + 9", "18"), ("7 + 7", "14"), ("5 + 5", "10"), ("8 + 8", "16"),
    ("15 + 5", "20"), ("12 + 8", "20"), ("20 − 6", "14"), ("20 − 11", "9"),
    ("13 + 7", "20"), ("2 + 2 + 2", "6"), ("5 + 5 + 5", "15"), ("10 + 10 + 10", "30"),
    ("3 + 3 + 3 + 3", "12"), ("4 + 4 + 4", "12"), ("10 − 7", "3"), ("20 − 15", "5"),
    ("18 + 2", "20"), ("9 + 1", "10"), ("20 − 14", "6"), ("6 + 4", "10"),
    ("16 + 4", "20"), ("3 + 3", "6"), ("2 + 2 + 2 + 2", "8"), ("20 − 9", "11"),
]

WEEK2_FACTS = [
    ("2 × 3", "6"), ("5 × 4", "20"), ("10 × 6", "60"), ("2 × 7", "14"), ("5 × 5", "25"),
    ("10 × 3", "30"), ("3 × 3", "9"), ("4 × 2", "8"), ("2 × 9", "18"), ("5 × 8", "40"),
    ("10 × 9", "90"), ("3 × 4", "12"), ("4 × 5", "20"), ("2 × 6", "12"), ("5 × 7", "35"),
    ("10 × 10", "100"), ("3 × 6", "18"), ("4 × 4", "16"), ("2 × 8", "16"), ("5 × 9", "45"),
    ("10 × 4", "40"), ("3 × 5", "15"), ("4 × 3", "12"), ("2 × 10", "20"), ("5 × 6", "30"),
    ("3 × 7", "21"), ("4 × 6", "24"), ("10 × 7", "70"), ("2 × 5", "10"), ("3 × 2", "6"),
]


def fluency_5(prs):
    fluency_div(prs, SPEEDY, ["- %s is different. It is timed." % SPEEDY])
    speedy_setup(prs, SPEEDY + ": Setting out", True, facts_steps(WEEK1_FACTS))
    speedy_quiz(prs, SPEEDY + ": Addition & Subtraction", WEEK1_FACTS,
                "addition and subtraction facts", [
                    "This is the addition and subtraction baseline: students compare with",
                    "the next odd-week %s, not with next week's multiplication." % SPEEDY,
                    "The first time runs past 5 minutes with the set-out - expected."])


def fluency_6(prs):
    fluency_div(prs, "Addition")
    set_up_page(prs, "Addition", check_first=True)
    I.model_slide(prs, "Addition with renaming", [
        ("Step 1", "Write T and O. Write 47, then + 38 under it. Rule a line.",
         [("t", 1, 2, "T", HDR), ("t", 1, 3, "O", HDR), ("t", 3, 0, "Q1", SQ)] +
         cells(3, 2, "47") + [("t", 4, 1, "+")] + cells(4, 2, "38") + [("h", 5, 1, 3)]),
        ("Ones", "7 + 8 = 15 ones. Write 5.", [("t", 5, 3, "5")]),
        ("Rename", "Rename 10 ones as 1 ten. Write a small 1 above the tens.",
         [("t", 3, 2, "1", {"small": True})]),
        ("Tens", "4 + 3 + 1 = 8 tens.", [("t", 5, 2, "8")]),
        ("Box it", "47 + 38 = 85. Box it.", [("box", 5, 2, 3)]),
    ], note_block(
        ["When the ones make 10 or more, we rename 10 ones as 1 ten.",
         "We say rename, not carry. The 1 is one ten."],
        clicks=["write 47, plus 38, rule a line.", "ones: 7 + 8 = 15. Write the 5.",
                "rename 10 ones as 1 ten - a small 1 above the tens.",
                "tens: 4 + 3 + 1 = 8 tens.", "85, boxed."]),
        base=margins("Addition"))
    I.choose3(prs, "Addition", sets(
        [("23 + 14", "37"), ("41 + 35", "76"), ("52 + 26", "78")],
        [("29 + 46", "75"), ("58 + 27", "85"), ("36 + 48", "84")],
        [("156 + 237", "393"), ("248 + 135", "383"), ("367 + 218", "585")]), note_block(
            ["Choose 3. Use columns. Rename when the ones make 10 or more."],
            do=["Circulate. Look for the small renamed 1 in the tens column."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3 questions. Set them out in columns.")


def fluency_7(prs):
    fluency_div(prs, "Subtraction")
    I.model_slide(prs, "Subtraction with renaming", [
        ("Step 1", "Write T and O. Write 52, then − 27 under it. Rule a line.",
         [("t", 1, 2, "T", HDR), ("t", 1, 3, "O", HDR), ("t", 3, 0, "Q1", SQ)] +
         cells(3, 2, "52") + [("t", 4, 1, "−")] + cells(4, 2, "27") + [("h", 5, 1, 3)]),
        ("Rename", "2 − 7? Not enough ones. Rename 1 ten as 10 ones.",
         [("x", 3, 2), ("t", 3, 2, "4", {"small": True}),
          ("x", 3, 3), ("t", 3, 3, "12", {"small": True})]),
        ("Ones", "12 − 7 = 5 ones.", [("t", 5, 3, "5")]),
        ("Tens", "4 tens − 2 tens = 2 tens.", [("t", 5, 2, "2")]),
        ("Box it", "52 − 27 = 25. Box it.", [("box", 5, 2, 3)]),
    ], note_block(
        ["When there are not enough ones, we rename 1 ten as 10 ones.",
         "5 tens becomes 4 tens. 2 ones becomes 12 ones."],
        clicks=["write 52, minus 27, rule a line.",
                "rename: cross out 5, write 4. Cross out 2, write 12.",
                "ones: 12 - 7 = 5.", "tens: 4 - 2 = 2 tens.", "25, boxed."]),
        base=margins("Subtraction"))
    I.choose3(prs, "Subtraction", sets(
        [("48 − 23", "25"), ("67 − 35", "32"), ("89 − 46", "43")],
        [("64 − 38", "26"), ("81 − 46", "35"), ("73 − 29", "44")],
        [("342 − 127", "215"), ("563 − 238", "325"), ("471 − 153", "318")]), note_block(
            ["Choose 3. Use columns. Rename when there are not enough ones."],
            do=["Circulate. Check the crossed-out ten and the new ones digit."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3 questions. Set them out in columns.")


def fluency_8(prs):
    fluency_div(prs, "Multiplication")
    I.model_slide(prs, "Multiplication with renaming", [
        ("Step 1", "Write T and O. Write 26, then × 3 under the ones. Rule a line.",
         [("t", 1, 2, "T", HDR), ("t", 1, 3, "O", HDR), ("t", 3, 0, "Q1", SQ)] +
         cells(3, 2, "26") + [("t", 4, 1, "×"), ("t", 4, 3, "3"), ("h", 5, 1, 3)]),
        ("Ones", "6 × 3 = 18 ones. Write 8.", [("t", 5, 3, "8")]),
        ("Rename", "Rename 10 ones as 1 ten. Small 1 above the tens.",
         [("t", 3, 2, "1", {"small": True})]),
        ("Tens", "2 tens × 3 = 6 tens. Add the 1: 7 tens.", [("t", 5, 2, "7")]),
        ("Box it", "26 × 3 = 78. Box it.", [("box", 5, 2, 3)]),
    ], note_block(
        ["Same columns as before. Now the ones make more than 10, so we rename."],
        clicks=["write 26, times 3, rule a line.", "ones: 6 x 3 = 18. Write the 8.",
                "rename 10 ones as 1 ten - small 1 above the tens.",
                "tens: 2 x 3 = 6, plus the 1 = 7 tens.", "78, boxed."]),
        base=margins("Multiplication"))
    I.choose3(prs, "Multiplication", sets(
        [("3 × 4", "12"), ("5 × 6", "30"), ("10 × 7", "70")],
        [("15 × 4", "60"), ("37 × 2", "74"), ("18 × 3", "54")],
        [("124 × 3", "372"), ("216 × 4", "864"), ("135 × 5", "675")]), note_block(
            ["Choose 3. Use columns. Add the renamed ten after you multiply."],
            do=["Circulate. Watch for the renamed 1 added AFTER multiplying the tens."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3 questions. Set them out in columns.")


def fluency_9(prs):
    fluency_div(prs, "Division")
    I.model_slide(prs, "Short division with renaming", [
        ("Step 1", "Write T and O. 72 goes inside. 4 goes outside.",
         [("t", 1, 2, "T", HDR), ("t", 1, 3, "O", HDR),
          ("t", 3, 0, "Q1", SQ), ("t", 3, 1, "4")] + cells(3, 2, "72") +
         [("vs", 2, 3, 3), ("h", 3, 2, 3)]),
        ("Tens", "7 tens ÷ 4 = 1 ten, 3 tens left over.", [("t", 2, 2, "1")]),
        ("Rename", "Rename 3 tens as 30 ones. Write a small 3 in front of the 2.",
         [("t", 3, 3, "3", {"corner": True})]),
        ("Ones", "32 ones ÷ 4 = 8. Write 8 above the 2.", [("t", 2, 3, "8")]),
        ("Box it", "72 ÷ 4 = 18. Box it.", [("box", 2, 2, 3)]),
    ], note_block(
        ["Sometimes the tens do not share evenly. The leftover tens are renamed as ones."],
        clicks=["72 inside, 4 outside, draw the bracket.",
                "tens: 7 tens shared by 4 is 1 ten, 3 tens left over.",
                "rename 3 tens as 30 ones - a small 3 next to the 2. 32 ones.",
                "ones: 32 divided by 4 is 8.", "18, boxed."]),
        base=margins("Division"))
    I.choose3(prs, "Division", sets(
        [("8 ÷ 2", "4"), ("15 ÷ 3", "5"), ("40 ÷ 10", "4")],
        [("54 ÷ 3", "18"), ("96 ÷ 4", "24"), ("65 ÷ 5", "13")],
        [("372 ÷ 3", "124"), ("456 ÷ 3", "152"), ("848 ÷ 4", "212")]), note_block(
            ["Choose 3. Warm and Spicy use short division. Rename leftover tens."],
            do=["Circulate. Look for the small renamed digit beside the ones."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix, then rule off.")]),
        prompt="Choose 3 questions. Use short division for Warm and Spicy.")


def fluency_10(prs):
    fluency_div(prs, SPEEDY, ["- %s again. This week: multiplication facts." % SPEEDY])
    speedy_setup(prs, SPEEDY + ": Get ready", False, facts_steps(WEEK2_FACTS))
    speedy_quiz(prs, SPEEDY + ": Multiplication", WEEK2_FACTS, "multiplication facts", [
        "This is the multiplication baseline: compare with the next even-week %s." % SPEEDY,
        "Grid-book flick while they work: check 5 books for margins, date, one digit",
        "per box and a rule-off. Re-teach the set-out to anyone still missing two or more."])


for _q, _a in WEEK1_FACTS + WEEK2_FACTS:
    check(_q, _a)
