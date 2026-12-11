"""
Session 1 - Add in Columns and Rename (Year 3/4, Term 4 Week 4).

Core: VC2M3N04 - add three-digit numbers using place value to partition and
regroup; VC2M4N06 - efficient written strategies (the column algorithm).

Floor: VC2M2N04 - add two-digit numbers (56 + 37: 5 tens and 3 tens is 8 tens,
6 + 7 is one 10 and 3, so 9 tens and 3). Ceiling: VC2M5N08 / N09 - larger
numbers in a money context, estimating to check the answer is reasonable.

The session turns on one move: when a column makes 10 or more, 10 of that unit
are renamed as 1 of the next unit up. Hinge 1 checks one rename; Hinge 2 checks
two in a row.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, add_shape, capture, textbox,
)
import _frac_vis as V
import _w6as_vis as A
import _va_vis as VA
from _va_vis import HEADS, alg_slide, big, mini_set_out, option_row, ring
from _va_common import (
    built, hinge, organiser, reteach, review_slide, vocab_card, you_do_extension,
    you_do_parts,
)

BOX = "□"


# ======================================================================================
# Daily Review - algebra: unknowns in equivalent number sentences
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Make Both Sides the Same",
        "Find the number in the box. Both sides of = must be the same amount.",
        [
            {"q": "6 + 8 = %s + 10" % BOX, "a": "%s = 4, because 14 = 4 + 10" % BOX},
            {"q": "9 + 7 = 10 + %s" % BOX, "a": "%s = 6, because 16 = 10 + 6" % BOX},
            {"q": "15 + 5 = %s + 12" % BOX, "a": "%s = 8, because 20 = 8 + 12" % BOX},
            {"q": "25 + 9 = 30 + %s" % BOX, "a": "%s = 4, because 34 = 30 + 4" % BOX},
        ],
        [
            "SAY:",
            "- Daily Review. Algebra from last week.",
            "- The equals sign means the same as. Both sides must be the same amount.",
            "- Work out the side you can, then find the box that makes the other",
            "  side match.",
            "- Write the box on your whiteboard. Write it... chin it... show me.",
            "",
            "DO:",
            "- About 30 seconds per question, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of VC2M4A01 (6 + 8 = box + 10 is the elaboration's own",
            "example). This is recall, not new teaching - keep it brisk.",
            "",
            "WATCH FOR:",
            "- Boards showing 14 for number 1. That student wrote the answer to the",
            "  left side and did not balance it. Ask: is 14 + 10 the same as 14?",
        ],
        question_size=26,
        answer_size=21,
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 8
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 8"

FLUENCY_MODEL = dict(
    title="I Do: Counting in Eights",
    icon_name="teacher",
    prompt="Watch the ones digits. What do you notice?",
    items=[8, 16, 24, 32, 40, 48, 56, 64, 72, 80],
    step_text="+8",
    steps=[
        {"show": [0, 1], "flag": 1,
         "text": "Start at 8. 8 + 8 is 16 ones. Rename: 10 ones become 1 ten, so 16."},
        {"show": [2, 3, 4],
         "text": "Keep adding 8: 24, 32, 40. Every time the ones pass 9, we rename."},
        {"show": [5, 6, 7, 8, 9],
         "text": "48, 56, 64, 72, 80. Ten jumps of 8 is 80."},
    ],
    rule="Pattern: the ones digits go 8, 6, 4, 2, 0, then repeat.",
    note_lines=[
        "SAY:",
        "- These are the multiples of 8. Count with me.",
        "- 8. Now 8 and 8 more is 16 ones. 10 of those ones become 1 ten: 16.",
        "- Keep going: 24, 32, 40. Each jump the ones go past 9, so we rename.",
        "- All the way to 80. Look at the ones digits. What pattern do you see?",
        "",
        "DO:",
        "- Choral count each box as it appears: everyone, together, on three.",
        "",
        "CLICK 1 - 8 and 16, and the rename.",
        "CLICK 2 - 24, 32, 40.",
        "CLICK 3 - the rest of the sequence to 80.",
        "CLICK 4 - the pattern in the ones digits.",
        "",
        "TEACHER NOTES:",
        "The ones digits run 8, 6, 4, 2, 0 and repeat - every multiple of 8 is even.",
        "Adding 8 is the same as adding 10 and taking 2, which helps the slow counters.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 8",
    icon_name="whiteboard",
    items=[8, 16, None, 32, 40, None, 56, None, 72, 80],
    step_text="+8",
    prompt="Write the three missing numbers on your whiteboard.",
    steps=[
        {"fill": [(2, "24")], "flag": 2,
         "text": "16 + 8: 6 ones + 8 ones is 14 ones. Rename 10 ones as 1 ten: 24."},
        {"fill": [(5, "48")], "text": "40 + 8 = 48. No rename - the ones stay under 10."},
        {"fill": [(7, "64")],
         "text": "56 + 8 = 64. The ones went past 9 again, so we rename."},
    ],
    rule="Multiples of 8 are double the multiples of 4: 4, 8, 12 ... doubled.",
    note_lines=[
        "SAY:",
        "- Your turn. Count in eights and fill the three red boxes.",
        "- Find the jump first. Every jump is plus 8.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 24, 48 and 64.",
        "",
        "CLICK 1 - 24, and the rename.",
        "CLICK 2 - 48.",
        "CLICK 3 - 64.",
        "BEFORE CLICK 4 - boards: how could the 4 times table help with 8s?",
        "CLICK 4 - the doubling link.",
        "",
        "WATCH FOR:",
        "- Boards showing 14 instead of 24. That student added 8 to the ones and",
        "  forgot that 6 and 8 ones make a new ten.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 8",
    worked=dict(
        items=[136, 144, 152, None, None],
        step_text="+8",
        answers={3: "160", 4: "168"},
        caption="136, 144, 152, 160, 168",
        hints=[
            "First, find the jump: 144 - 136 = 8.",
            "Next, add the jump to the last number.",
            "Then, check the jump is the same every time.",
        ],
    ),
    questions=[
        ("8, 16, 24, __, __", "32, 40"),
        ("32, 40, 48, __, __", "56, 64"),
        ("48, __, 64, __, 80", "56, 72"),
        ("64, 72, __, __, 96", "80, 88"),
        ("80, 88, __, __, 112", "96, 104"),
        ("Is 74 a multiple of 8?", "No: 72, then 80."),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Find the jump first, then keep it the same.",
        "- Number 6 is a thinking one. Count in eights and see if you land on 74.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Numbers 3 and 4 have gaps in the middle, so students use the jump in both",
        "directions. Number 5 crosses 100: 96 + 8 is 104, not 14.",
    ],
)


# ======================================================================================
# Launch - put the blocks together
# ======================================================================================

MAT_X, MAT_Y, MAT_W, MAT_H = 0.80, 2.15, 8.10, 3.60
COL = MAT_W / 3.0
UNIT = 0.62


def _place(sl, y, hundreds, tens, ones):
    """Blocks for one number, each place inside its own column of the mat."""
    parts = {"h": [], "t": [], "o": []}
    for i in range(hundreds):
        parts["h"] += VA.flat(sl, MAT_X + 0.20 + i * (UNIT + 0.10), y, UNIT)
    for i in range(tens):
        parts["t"] += VA.rod(sl, MAT_X + COL + 0.25 + i * 0.22, y, length=UNIT)
    parts["o"] += VA.cubes(sl, MAT_X + 2 * COL + 0.25, y + 0.02, ones, cell=0.26,
                           gap=0.05, per_col=2)
    return parts["h"] + parts["t"] + parts["o"]


def launch(prs):
    def draw(sl):
        VA.place_mat(sl, MAT_X, MAT_Y, MAT_W, MAT_H)
        return [
            capture(sl, lambda: [_place(sl, 2.80, 2, 1, 4), textbox(
                sl, 9.20, 2.80, 3.60, 0.62, "214", size=30, bold=True,
                color=CHALK, anchor=MSO_ANCHOR.MIDDLE)]),
            capture(sl, lambda: [_place(sl, 3.75, 3, 2, 5), textbox(
                sl, 9.20, 3.75, 3.60, 0.62, "+ 325", size=30, bold=True,
                color=CHALK, anchor=MSO_ANCHOR.MIDDLE)]),
            capture(sl, lambda: [
                textbox(sl, MAT_X, 4.62, COL, 0.50, "5 hundreds", size=20, bold=True,
                        color=GREEN, align=PP_ALIGN.CENTER),
                textbox(sl, MAT_X + COL, 4.62, COL, 0.50, "3 tens", size=20,
                        bold=True, color=GREEN, align=PP_ALIGN.CENTER),
                textbox(sl, MAT_X + 2 * COL, 4.62, COL, 0.50, "9 ones", size=20,
                        bold=True, color=GREEN, align=PP_ALIGN.CENTER),
            ] + V.answer_banner(sl, 9.20, 4.55, 3.60, "539", size=30, h=0.66)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.80, 6.05, 11.90,
                "Each place stays in its column. But what if the ones make 10 or more?",
                size=20, h=0.66)),
        ]

    return built(
        prs, "Put the Blocks Together", "materials", draw,
        [
            "SAY:",
            "- Here is 214 in blocks: 2 hundreds, 1 ten and 4 ones.",
            "- And here is 325: 3 hundreds, 2 tens and 5 ones.",
            "- Push each place together. 5 hundreds, 3 tens, 9 ones. That is 539.",
            "- Every place stayed in its own column. That is why we line up.",
            "- But what happens if the ones make 10 or more? Turn and tell your",
            "  partner what you think we do.",
            "",
            "DO:",
            "- Build both numbers with real MAB on a place mat as the slide builds.",
            "- After turn and tell, cold call two pairs: what did your partner say?",
            "",
            "CLICK 1 - 214 in blocks.",
            "CLICK 2 - 325 in blocks.",
            "CLICK 3 - each place joined, and the total.",
            "CLICK 4 - the question for today.",
            "",
            "TEACHER NOTES:",
            "214 + 325 is the VC2M3N04 elaboration's own example: proportional",
            "models of numbers to assist in calculations. Some students may remember",
            "the written method from Term 3; if it feels new, that is okay.",
            "The VC2M2N04 elaborations suggest First Nations stories and dances that",
            "show the balance between adding and taking away. A local example from a",
            "respected source (ask your Koorie Engagement Support Officer) can open",
            "Session 2 the same way.",
        ],
        prompt="214 + 325. What do the blocks show?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_algorithm(sl, cx, top, cw, ch):
    scale = 0.60
    w, h = VA.set_out_size(scale)
    mini_set_out(sl, cx - w / 2.0 + 0.70 * scale, top + 0.12, ["2", "4", "7"],
                 ["1", "3", "6"], "+", above={1: "1"}, answer=["3", "8", "3"],
                 scale=scale)
    textbox(sl, cx - 2.10, top + 2.18, 4.20, 0.36, "the same steps every time",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_rename(sl, cx, top, cw, ch):
    """Ten ones above, the rename arrow, one ten below."""
    cell, gap = 0.30, 0.04
    cubes_w = A.ones_width(10, cell=cell, gap=gap)
    rod_w = cell * 10
    textbox(sl, cx - 2.10, top + 0.12, 4.20, 0.34, "10 ones", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    A.ones_blocks(sl, cx - cubes_w / 2.0, top + 0.50, 10, cell=cell, gap=gap)
    arrow = add_shape(sl, MSO_SHAPE.DOWN_ARROW, cx - 0.15, top + 0.94, 0.30, 0.40)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = RED
    arrow.line.fill.background()
    textbox(sl, cx + 0.24, top + 0.98, 1.60, 0.34, "rename", size=14, bold=True,
            color=RED)
    A.ten_rod(sl, cx - rod_w / 2.0, top + 1.44, cell=cell)
    textbox(sl, cx - 2.10, top + 1.82, 4.20, 0.34, "1 ten", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 2.18, 4.20, 0.34, "same amount, new unit", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Algorithm. A set method - the same steps, in the same order, every time.",
    "- Rename. Swap 10 of one unit for 1 of the next unit up.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word so the picture sticks.",
    "",
    "TEACHER NOTES:",
    "Rename is the word for the whole week. Never carry or borrow - the ten does",
    "not travel, it changes unit.",
]


def vocab_algorithm(prs):
    def example(sl, x, y, w, h):
        scale = 0.62
        mini_set_out(sl, x + 0.75, y + 0.05, ["2", "4", "7"], ["1", "3", "6"], "+",
                     above={1: "1"}, answer=["3", "8", "3"], scale=scale)
        textbox(sl, x + 3.05, y + 0.20, 2.25, 1.90,
                ["1. Line up", "2. Ones first", "3. Rename?", "4. Check it"],
                size=17, bold=True, color=CHALK, space_after=6)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.20, 5.10, 0.70, "247 + 136 = ?", size=32,
                bold=True, color=BLACK)
        textbox(sl, x + 0.10, y + 1.00, 5.10, 0.60, "2 + 1 = 3,  4 + 3 = 7,  7 + 6 = 13",
                size=19, color=RED)
        textbox(sl, x + 0.10, y + 1.62, 5.10, 0.50, "Answer: 3713?", size=24,
                bold=True, color=RED)

    return vocab_card(
        prs, "Algorithm",
        "A set method we follow the same way, in the same order, every time.",
        ["The column algorithm:", "line up, then start at the ones."],
        ["No columns and no renaming.", "3713 is far too big."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Algorithm. Say it with me.",
            "- An algorithm is a set method. Same steps, same order, every time.",
            "- Our column algorithm has four questions: line up, ones first,",
            "  rename, check it.",
            "- Non-example: this student added each pair of digits and wrote them",
            "  side by side. 3713 cannot be right - 247 and 136 are both under 300.",
            "",
            "DO:",
            "- Read the four steps on the left together.",
            "- Ask: how do we know 3713 is too big? Cold call one student.",
            "",
            "WATCH FOR:",
            "- Students who start at the hundreds. The order is part of the method.",
        ])


def vocab_rename(prs):
    def example(sl, x, y, w, h):
        mini_set_out(sl, x + 0.80, y + 0.02, ["", "4", "7"], ["", "3", "6"], "+",
                     above={1: "1"}, answer=["", "8", "3"], scale=0.62)
        textbox(sl, x + 3.15, y + 0.15, 2.15, 2.00,
                ["7 + 6 = 13 ones.", "That is 1 ten", "and 3 ones.", "Write 3.",
                 "Rename the ten."], size=16, color=CHALK)

    def nonexample(sl, x, y, w, h):
        mini_set_out(sl, x + 0.80, y + 0.02, ["", "4", "7"], ["", "3", "6"], "+",
                     answer=["", "7", "13"], scale=0.62, answer_color=RED)
        textbox(sl, x + 3.15, y + 0.15, 2.15, 2.00,
                ["13 will not fit", "in the ones", "column. Only one", "digit per",
                 "column."], size=16, color=CHALK)

    return vocab_card(
        prs, "Rename",
        "Swap 10 of one unit for 1 of the next unit up. The amount stays the same.",
        ["10 ones became 1 ten.", "47 + 36 = 83."],
        ["Two digits crammed into", "one column: 713 is wrong."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Rename. Say it with me.",
            "- 7 ones and 6 ones is 13 ones. That is 1 ten and 3 ones.",
            "- We write the 3 in the ones and rename the ten into the tens column.",
            "- Some books call this carrying. We say rename, because the ten does",
            "  not travel - 10 ones become 1 ten.",
            "- The curriculum calls this regroup. Regroup and rename mean the same.",
            "",
            "DO:",
            "- Point to the small 1 above the tens on the example.",
            "- Ask: why is 713 wrong? Turn and tell, then cold call.",
            "",
            "WATCH FOR:",
            "- Students who write the whole 13 under the ones column.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    return alg_slide(
        prs, "I Do: One Rename", "teacher",
        ["2", "4", "7"], ["1", "3", "6"], "+",
        [
            {"text": "Line up the places. Hundreds, tens and ones each get a column."},
            {"ring": 2, "text": "Ones first. 7 ones + 6 ones = 13 ones."},
            {"ans": (2, "3"), "above": {1: "1"}, "flag": "10 ones become 1 ten",
             "text": "13 ones is 1 ten and 3 ones. Write 3. Rename the 1 ten."},
            {"ring": 1, "ans": (1, "8"),
             "text": "Tens: the renamed 1 ten + 4 tens + 3 tens = 8 tens."},
            {"ring": 0, "ans": (0, "3"),
             "text": "Hundreds: 2 hundreds + 1 hundred = 3 hundreds."},
        ],
        "= 383.  Estimate: 250 + 140 = 390. Close!",
        [
            "SAY:",
            "- Watch me. 247 plus 136.",
            "- First I line up the places: hundreds, tens, ones.",
            "- I always start in the ones. 7 and 6 is 13 ones.",
            "- 13 ones is 1 ten and 3 ones. I write the 3, and I rename the ten.",
            "- The small 1 above the tens is that renamed ten.",
            "- Tens: 1 and 4 and 3 is 8 tens. Hundreds: 2 and 1 is 3. 383.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is it lined up? Yes. Which column first? The ones.",
            "- Did the ones make 10 or more? Yes, 13 - so I rename.",
            "- Check it: about 250 and 140 is 390. 383 is close. It makes sense.",
            "",
            "DO:",
            "- Model on the board with MAB beside the set-out: trade 10 cubes for a rod",
            "  at click 3.",
            "",
            "CHECK (mid-model): before click 4 - boards: how many tens, with the renamed ten? Write it... chin it... show me. Expect 8.",
            "",
            "CLICK 1 - line up.",
            "CLICK 2 - the ones column.",
            "CLICK 3 - write 3, rename 1 ten.",
            "CLICK 4 - the tens, with the renamed ten.",
            "CLICK 5 - the hundreds.",
            "CLICK 6 - the answer and the estimate check.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. Say rename, never carry.",
        ],
        prompt="247 + 136. Line up, then start in the ones.",
        answer_size=22,
    )


def i_do_2(prs):
    return alg_slide(
        prs, "I Do: Rename Twice", "teacher",
        ["4", "5", "8"], ["3", "7", "6"], "+",
        [
            {"ring": 2, "text": "Ones first. 8 ones + 6 ones = 14 ones."},
            {"ans": (2, "4"), "above": {1: "1"}, "flag": "10 ones become 1 ten",
             "text": "14 ones is 1 ten and 4 ones. Write 4. Rename the 1 ten."},
            {"ring": 1, "text": "Tens: the renamed 1 ten + 5 tens + 7 tens = 13 tens."},
            {"ans": (1, "3"), "above": {0: "1"}, "flag": "10 tens become 1 hundred",
             "text": "13 tens is 1 hundred and 3 tens. Write 3. Rename the hundred."},
            {"ring": 0, "ans": (0, "8"),
             "text": "Hundreds: 1 hundred + 4 hundreds + 3 hundreds = 8 hundreds."},
        ],
        "= 834.  Estimate: 460 + 380 = 840. Close!",
        [
            "SAY:",
            "- This time two columns need renaming. Watch me. 458 plus 376.",
            "- Ones: 8 and 6 is 14 ones. Write 4, rename 1 ten.",
            "- Tens: the renamed ten, 5 tens and 7 tens is 13 tens.",
            "- 13 tens is too many for the tens column. 10 tens become 1 hundred.",
            "- I write 3 and rename the hundred. Hundreds: 1 and 4 and 3 is 8.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- The tens made 13. Same move as the ones? Yes - 10 tens become",
            "  1 hundred, just like 10 ones became 1 ten.",
            "- Check it: about 460 and 380 is 840. 834 is close. It makes sense.",
            "",
            "DO:",
            "- Tap each small renamed digit before you add its column.",
            "",
            "CHECK (mid-model): before click 4 - boards: 13 tens. What do we write, what do we rename? Expect write 3, rename 1 hundred.",
            "",
            "CLICK 1 - the ones column.",
            "CLICK 2 - write 4, rename 1 ten.",
            "CLICK 3 - the tens column.",
            "CLICK 4 - write 3, rename 1 hundred.",
            "CLICK 5 - the hundreds.",
            "CLICK 6 - the answer and the estimate check.",
            "",
            "TEACHER NOTES:",
            "Success criterion 3. The rename is the same move in every column - say",
            "that out loud, it is what makes the algorithm work for any size number.",
        ],
        prompt="458 + 376. Two columns make 10 or more.",
        answer_size=22,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "273"), ("B", "283"), ("C", "2713"), ("D", "383")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "B - 156 + 127 = 283",
                                      size=24, h=0.62)),
            capture(sl, lambda: mini_set_out(
                sl, 9.30, 3.40, ["1", "5", "6"], ["1", "2", "7"], "+",
                above={1: "1"}, answer=["2", "8", "3"], scale=0.55)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["6 + 7 = 13 ones. Write 3, rename 1 ten.",
                            "1 + 5 + 2 = 8 tens. 1 + 1 = 2 hundreds."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "156 + 127 = ?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Forgetting the renamed ten",
        "Students who choose A write the 3 ones but never add the 1 ten they "
        "renamed, so the tens show 7 instead of 8. C writes 13 in the ones column. "
        "Tap the small 1 above the tens before you add that column.",
        [
            "SAY:",
            "- 156 plus 127. Which answer is right?",
            "- Set it out on your board first, then choose the letter.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the set-out, with the renamed ten.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        a = VA.mab(sl, 0.95, 2.40, 0, 5, 6)
        textbox(sl, 0.95 + a["w"] + 0.10, 2.65, 0.50, 0.60, "+", size=34, bold=True,
                color=BLACK)
        VA.mab(sl, 0.95 + a["w"] + 0.70, 2.40, 0, 3, 7)
        mini_set_out(sl, 9.30, 2.15, ["", "5", "6"], ["", "3", "7"], "+",
                     above={1: "1"}, answer=["", "9", "3"], scale=0.62)
        textbox(sl, 0.95, 4.10, 7.60, 2.40,
                ["6 ones + 7 ones = 13 ones. That is 1 ten and 3 ones.",
                 "5 tens + 3 tens + the 1 renamed ten = 9 tens.",
                 "9 tens and 3 ones is 93."],
                size=21, color=BLACK, space_after=10)
        V.answer_banner(sl, 0.95, 5.95, 11.40, "56 + 37 = 93", size=26, h=0.66)

    return reteach(
        prs, "Rename 10 Ones",
        "Use blocks. When the ones make 10 or more, swap 10 ones for 1 ten.",
        draw,
        [
            "SAY:",
            "- 56 is 5 tens and 6 ones. 37 is 3 tens and 7 ones.",
            "- Push the ones together: 13 ones. That is too many for one column.",
            "- Swap 10 ones for 1 ten rod. Now we have 3 ones.",
            "- Tens: 5 and 3 and the new one is 9 tens. 56 plus 37 is 93.",
            "",
            "DO:",
            "- Every student builds it with MAB: trade 10 cubes for a rod.",
            "- Try next on boards: 28 + 45. Expect 73.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return alg_slide(
        prs, "We Do: The Library Books", "turntalk",
        ["3", "6", "5"], ["2", "8", "7"], "+",
        [
            {"ring": 2, "ans": (2, "2"), "above": {1: "1"},
             "flag": "10 ones become 1 ten",
             "text": "I do the ones: 5 + 7 = 12 ones. Write 2, rename 1 ten."},
            {"ring": 1, "text": "Your turn on boards: add the tens. Use the renamed ten."},
            {"ans": (1, "5"), "above": {0: "1"}, "flag": "10 tens become 1 hundred",
             "text": "1 + 6 + 8 = 15 tens. Write 5, rename 1 hundred."},
            {"ring": 0, "text": "Boards again: add the hundreds."},
            {"ans": (0, "6"), "text": "1 + 3 + 2 = 6 hundreds."},
        ],
        "652 books.  Estimate: 370 + 290 = 660.",
        [
            "SAY:",
            "- The library has 365 books. It buys 287 more. How many now?",
            "- Turn and tell: do we add or take away? Add - we are joining.",
            "- I will do the ones. 5 and 7 is 12 ones. Write 2, rename 1 ten.",
            "- Your turn: add the tens on your board. Do not forget the renamed ten.",
            "- Write it... chin it... show me.",
            "- Now the hundreds. Write it... chin it... show me.",
            "",
            "DO:",
            "- Copy the set-out on the board as you go. Students copy it too.",
            "- After the tens, cold call: How do you know it is 15 tens? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... tens because ...",
            "",
            "CLICK 1 - the ones, done by the teacher.",
            "CLICK 2 - students add the tens.",
            "CLICK 3 - the tens answer and the rename.",
            "CLICK 4 - students add the hundreds.",
            "CLICK 5 - the hundreds answer.",
            "CLICK 6 - the answer and the estimate.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher does the first column, students do",
            "the rest. If boards show 55 tens or 14 tens, re-model the tens column",
            "with rods before the hundreds.",
        ],
        prompt="The library has 365 books. It buys 287 more. How many now?",
        answer_size=22,
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "713"), ("B", "723"), ("C", "823"), ("D", "71113")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        return [
            capture(sl, lambda: [ring(sl, centres[2][0], centres[2][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "C - 478 + 345 = 823",
                                      size=24, h=0.62)),
            capture(sl, lambda: mini_set_out(
                sl, 9.30, 3.40, ["4", "7", "8"], ["3", "4", "5"], "+",
                above={1: "1", 0: "1"}, answer=["8", "2", "3"], scale=0.55)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["13 ones: write 3, rename 1 ten.",
                            "12 tens: write 2, rename 1 hundred."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "478 + 345 = ?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Forgetting the second rename",
        "Students who choose B rename the ones correctly but stop there. The tens "
        "make 12 tens, so 10 tens become 1 hundred - and that hundred must be added "
        "to the hundreds column. A renames nothing; D writes every column total.",
        [
            "SAY:",
            "- 478 plus 345. Which answer is right?",
            "- Think: how many columns need a rename?",
            "- Set it out first. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the set-out, with both renames.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose C: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        rods = []
        for i in range(12):
            rods += VA.rod(sl, 1.00 + i * 0.34, 2.45, length=1.10)
        VA.ring(sl, 2.60, 3.00, 3.75, 1.60, color=RED)
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, 5.45, 2.85, 1.00, 0.34)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = RED
        arrow.line.fill.background()
        textbox(sl, 5.15, 2.40, 1.60, 0.36, "rename", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)
        VA.flat(sl, 6.80, 2.45, 1.10)
        for i in range(2):
            VA.rod(sl, 8.10 + i * 0.34, 2.45, length=1.10)
        textbox(sl, 6.60, 3.66, 2.40, 0.36, "1 hundred, 2 tens", size=16, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 4.20, 11.40, 1.60,
                ["70 + 50: 7 tens + 5 tens = 12 tens.",
                 "10 tens become 1 hundred. 12 tens = 1 hundred and 2 tens = 120.",
                 "In columns: write 2 in the tens, rename the 1 hundred."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "70 + 50 = 120", size=26, h=0.66)

    return reteach(
        prs, "Rename 10 Tens",
        "10 tens become 1 hundred - the same move as 10 ones becoming 1 ten.",
        draw,
        [
            "SAY:",
            "- 7 tens and 5 tens is 12 tens. Count the rods with me.",
            "- 10 tens make 1 hundred. Swap them for a flat.",
            "- 12 tens is 1 hundred and 2 tens. That is 120.",
            "",
            "DO:",
            "- Students trade 10 rods for 1 flat with real MAB.",
            "- Try next on boards: 85 + 63. Expect 148 - the tens make 14 tens.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

EX_SCALE = 0.48


def _example(top, bottom, answer, above, lines, headers=HEADS):
    def draw(sl, x, y, w, h):
        mini_set_out(sl, x + 0.36, y, top, bottom, "+", answer=answer, above=above,
                     scale=EX_SCALE, headers=headers)
        textbox(sl, x + 2.02, y + 0.10, w - 2.02, h - 0.10, lines, size=13,
                bold=True, color=CHALK, space_after=3)
    return draw


YOU_DO_PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, line up tens and ones.", "Next, add the ones. Rename?",
               "Then, add the tens."],
     "worked": _example(["5", "6"], ["3", "7"], ["9", "3"], {0: "1"},
                        ["6 + 7 = 13", "Write 3.", "Rename 1 ten.", "1 + 5 + 3 = 9"],
                        headers=["T", "O"]),
     "ex_h": 2.05, "q_size": 20, "a_size": 20, "a_dy": 0.0, "a_dx": 2.25,
     "questions": [("34 + 25", "= 59"), ("47 + 36", "= 83"), ("58 + 27", "= 85")]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, line up the places.", "Next, add the ones. Rename?",
               "Then, add tens and hundreds."],
     "worked": _example(["2", "4", "7"], ["1", "3", "6"], ["3", "8", "3"], {1: "1"},
                        ["7 + 6 = 13", "Write 3.", "Rename 1 ten.", "8 tens, 3 hundreds"]),
     "ex_h": 2.05, "q_size": 20, "a_size": 20, "a_dy": 0.0, "a_dx": 2.25,
     "questions": [("325 + 147", "= 472"), ("418 + 265", "= 683"),
                   ("562 + 174", "= 736")]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, add the ones. Rename?", "Next, add the tens. Rename?",
               "Then, estimate to check."],
     "worked": _example(["4", "5", "8"], ["3", "7", "6"], ["8", "3", "4"],
                        {1: "1", 0: "1"},
                        ["14 ones: rename", "13 tens: rename", "Check:",
                         "460 + 380 = 840"]),
     "ex_h": 2.05, "q_size": 20, "a_size": 20, "a_dy": 0.0, "a_dx": 2.25,
     "questions": [("267 + 158", "= 425"), ("389 + 446", "= 835"),
                   ("575 + 268", "= 843")]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Add in Columns", YOU_DO_PARTS,
        top_line="Work in your grid book. Start with Part 1. One digit in each square.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Each part has its own example. Copy the set-out: one digit per square.",
            "- Part 2 renames once. Part 3 renames twice, then you estimate to check.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A or C in Hinge 1.",
            "- MAB on the tables for anyone who needs to build it.",
            "- Print the Enabling Scaffold for anyone who needs the columns drawn.",
            "- Feedback names the step: You renamed the ten and added it - that is",
            "  why your tens are right.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same order.",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 59  (b) 83  (c) 85.",
            "Part 2: (d) 472  (e) 683  (f) 736 - (f) renames in the tens, not the ones.",
            "Part 3: (g) 425  (h) 835  (i) 843.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (f) 562 + 174: students who write 636 forgot the renamed hundred.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    scale = 0.60
    mini_set_out(sl, x + 0.62, y + 0.05, ["2", "6", "4", "8"], ["1", "7", "8", "5"],
                 "+", above={2: "1", 1: "1", 0: "1"}, answer=["4", "4", "3", "3"],
                 scale=scale, headers=["Th", "H", "T", "O"])
    textbox(sl, x + 3.55, y + 0.10, w - 3.55, 2.00,
            ["Estimate first:", "2600 + 1800", "= 4400", "", "4433 is close.",
             "It is reasonable."], size=15, bold=True, color=CHALK)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, estimate: round each number.",
         "Next, add in columns. Rename as you go.",
         "Then, compare. Is your answer close?"],
        _ex_extension,
        [
            ("A school raised $2465 in Term 1 and $1878 in Term 2. How much "
             "altogether? Estimate first.",
             "$4343  (estimate $2500 + $1900 = $4400)"),
            ("Mo says 3576 + 2849 = 5325. Estimate. Is he right? Fix it.",
             "No. About 3600 + 2800 = 6400. It is 6425."),
            ("Use the digits 1 to 6 once each. Make two 3-digit numbers with the "
             "biggest total.",
             "642 + 531 = 1173 (or 641 + 532)"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- These numbers have thousands. The moves are the same: ones first,",
            "  rename when a column makes 10 or more.",
            "- Estimate first, every time. If your answer is far from the estimate,",
            "  something went wrong.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these problems on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 4343 dollars. (k) No - 6425; Mo forgot to add the",
            "renamed thousand and wrote a 3 in the hundreds. (l) 1173: the biggest",
            "digits go in the hundreds, the smallest in the ones.",
            "Level 5 descriptors VC2M5N08 (reasonableness by estimating) and",
            "VC2M5N09 (financial contexts).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (l), students who put big digits in the ones. Ask: which place is",
            "  worth the most?",
        ],
        blurb="Level 5: estimate",
        worked_heading="Worked example - estimate, then add",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Number: Add in Columns and Rename",
    header_notes=[
        "SAY:",
        "- This week is all about working in columns.",
        "- Today: adding, and renaming 10 ones as 1 ten.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 4, Session 1 of 4. This is the foundation for the week -",
        "Session 2 runs the rename the other way, Session 3 uses it to multiply.",
        "Have MAB on the front bench and a tub per pair.",
        "",
        "PRIOR KNOWLEDGE: place value of 3-digit numbers, and adding 2-digit",
        "numbers. If 2-digit adding is shaky, use MAB and the re-teach slides.",
        "",
        "DECISION POINTS: Hinge 1 (one rename), Hinge 2 (two renames), Exit Ticket.",
    ],
    review_focus="Make Both Sides of the Equals Sign the Same",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Algebra from last week.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Week 3 algebra unit. Keep it brisk - this is",
        "recall, not new teaching. About 4 minutes.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Blocks in Columns",
    launch_materials="Base-ten blocks (MAB) and a place mat per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch, open your tubs and build it with me.",
        "",
        "DO:",
        "- Set out 214 and 325 in MAB on a place mat before the lesson.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 1)),
    intention="We are learning to add 3-digit numbers in columns and rename when a "
              "column makes 10 or more.",
    criteria=["add two 2-digit numbers in columns, like 56 + 37.",
              "rename 10 ones as 1 ten, like 247 + 136.",
              "rename in two columns and estimate to check, like 458 + 376."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: columns let us add big numbers we cannot hold in our heads.",
        "- Now the success criteria. Read each I can statement with me.",
        "- By the end you will check yourself against all three.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (two-digit adding), so it is in reach for",
        "everyone. The second is today's new move. The third adds the second",
        "rename and the estimate habit we want all week.",
    ],
    word_a="Algorithm",
    word_b="Rename",
    mini_a=mini_algorithm,
    mini_b=mini_rename,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_algorithm,
    vocab_b=vocab_rename,
    explore_title="Add in Columns and Rename",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Practice sheet has the same questions as the first Your Turn",
        "  slide, with the columns drawn and room to work. Print it only if your",
        "  class needs paper. Click the link to open it.",
        "- Print the Enabling Scaffold before the lesson for students who need",
        "  the columns already drawn.",
        "- Keep MAB on the tables.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show your set-out.",
    exit_questions=("346 + 278",
                    "Mia says 265 + 158 = 313. Find her mistake and fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Set out question 1 in columns. For question 2, find Mia's mistake.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 624 (two renames). Mia did not rename: 13 ones and 11 tens were",
        "written as 3 and 1. The answer is 423.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who cannot find Mia's",
        "  mistake need the re-teach slides before Session 2.",
        "",
        "SORT THE BOARDS for next session:",
        "- Both right: start Your Turn at Part 2.",
        "- Question 1 right only: Part 2 with the worked example, check in first.",
        "- Neither: Part 1 with the Enabling Scaffold and blocks; re-teach first.",
    ],
    reflect_criteria=["I can add two 2-digit numbers in columns.",
                      "I can rename 10 ones as 1 ten.",
                      "I can rename in two columns and estimate to check."],
    reflect_question="Turn and talk: how do you know when to rename? What was "
                     "tricky today?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: how do you know when to rename? What",
        "  was tricky today, and what will you do next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: when a column makes 10 or more, 10 of that unit become 1 of",
        "the next. Tomorrow we rename the other way, for subtraction.",
    ],
)
