"""
Session 2 - Equal Groups and Times as Many (Year 3/4, Term 4 Week 8).

Core: VC2M3N05 / VC2M4N06 - represent multiplication problems with arrays,
bar models and number sentences, and solve 2-digit x 1-digit in columns;
VC2M3N08 / VC2M4N09 - model equal-groups situations ("4 tomato plants each
have 6 tomatoes") and comparison situations ("Maryam read 4 times as many
books" - the VC2M4N09 elaboration's own example), interpreting the answer in
context.

Floor: VC2M2N05 / VC2M2A03 / VC2M2A04 - arrays, repeated addition, twos facts
("Four trays of biscuits with 6 on each tray"). Ceiling: VC2M5N06 (larger
numbers, doubling strategy), VC2M4N05 (multiplying by 10) and the VC2M4N09
rounding trick (5 x $96 = 5 x $100 less $20).

Hinge 1 checks the decision (times as many is multiply, not add); Hinge 2
checks the renamed tens inside a story.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
import _frac_vis as V
import _sh_vis as SH
import _va_vis as VA
import _alg_vis as AL
import _wp_vis as WP
from _wp_vis import BOX, mini_cols, option_row, ring, sentence
from _wp_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)


# ======================================================================================
# Daily Review - shape: recognise and name 3D objects
# ======================================================================================

def _object(name):
    def draw(sl, x, y, w, h):
        SH.draw_object(sl, name, x + w - 1.75, y - 0.02, 1.45, h + 0.02)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Name the 3D Object",
        "Name each object on your whiteboard.",
        [
            {"q": "Name this object.", "a": "cone", "draw": _object("cone")},
            {"q": "Name this object.", "a": "rectangular prism",
             "draw": _object("rectangular prism")},
            {"q": "Name this object.", "a": "square pyramid",
             "draw": _object("square pyramid")},
            {"q": "A ball is shaped like a ...", "a": "sphere",
             "draw": _object("sphere")},
        ],
        [
            "SAY:",
            "- Daily Review. Naming 3D objects.",
            "- Write the name on your board. Spell it as best you can.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 30 seconds per question, then reveal.",
            "- After each reveal ask: where do you see one of these at home?",
            "",
            "CLICK 1 - cone.",
            "CLICK 2 - rectangular prism.",
            "CLICK 3 - square pyramid: the base is a square.",
            "CLICK 4 - sphere.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval from Week 5: recognise and name cubes, rectangular",
            "prisms, cylinders, pyramids, cones and spheres.",
            "",
            "WATCH FOR:",
            "- Boards saying triangle for the pyramid. Triangle is the 2D face;",
            "  ask: what is the whole object called?",
        ],
        question_size=21,
        answer_size=22,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Add or Subtract?",
        [
            {"q": "524 pies. 286 were sold. How many are left?",
             "a": "524 - 286 = 238 pies"},
            {"q": "Pip had 345 beads and got 178 more. Pip wrote 345 - 178 = 167. "
                  "Fix it.",
             "a": "The whole is missing: 345 + 178 = 523"},
        ],
        [
            "SAY:",
            "- Do Now. Two problems from yesterday.",
            "- Draw the bar first: is the whole or a part missing?",
            "- Write it... chin it... show me.",
            "",
            "CLICK 1 - 238 pies: a part is missing, subtract.",
            "CLICK 2 - Pip should add: the beads join, so the whole is missing.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Session 1. Question 2 is an example with an error.",
        ],
    )


# ======================================================================================
# Number Fluency - rounding to the nearest 100
# ======================================================================================

FLUENCY_FOCUS = "Rounding to the Nearest 100"

FLUENCY_MODEL = dict(
    title="I Do: Round to the Nearest 100",
    icon_name="teacher",
    value=368, place=100,
    prompt="Round 368 to the nearest 100. Which hundred is it closer to?",
    steps=[
        "Rounding to hundreds. 368 is between 300 and 400.",
        "Halfway between 300 and 400 is 350.",
        "Look at the tens digit: 6. 6 is 5 or more, so round up.",
        "368 is closer to 400.",
    ],
    rule="368 rounds to 400",
    note_lines=[
        "SAY:",
        "- Watch me round 368 to the nearest hundred.",
        "- The hundreds digit is 3, so 368 is between 300 and 400.",
        "- Halfway is 350.",
        "- Now the digit to the right of the hundreds: the tens digit, 6.",
        "  6 is 5 or more, so 368 rounds up to 400.",
        "",
        "THINK ALOUD:",
        "- Yesterday the ones digit decided. Today we round to hundreds, so the",
        "  tens digit decides. It is always the place just to the right.",
        "",
        "CHECK (mid-model): before click 3 - boards: which digit decides?",
        "Write it... chin it... show me. Expect the tens digit, 6.",
        "",
        "CLICK 1 - the hundreds digit and the two hundreds either side.",
        "CLICK 2 - halfway, 350.",
        "CLICK 3 - the tens digit, and the 5-or-more rule.",
        "CLICK 4 - the arrow to the nearer hundred.",
        "CLICK 5 - the answer.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Round to the Nearest 100",
    items=[(432, 100), (651, 100), (1250, 100)],
    note_lines=[
        "SAY:",
        "- Your turn. Round each number to the nearest hundred.",
        "- Find the hundreds either side, then look at the tens digit.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 400, 700 and 1300.",
        "",
        "CLICK 1 - 432 rounds to 400.",
        "CLICK 2 - 651 rounds to 700.",
        "CLICK 3 - 1250 rounds to 1300. Halfway rounds up.",
        "",
        "WATCH FOR:",
        "- 1250 rounded to 1200 or 2000. Ask: which two hundreds is it between?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Nearest 100",
    worked=dict(
        value=749, place=100, caption="749 rounds to 700",
        hints=[
            "First, find the hundreds either side: 700 and 800.",
            "Next, look at the tens digit: 4.",
            "Then, 4 or less rounds down: 700.",
        ],
    ),
    questions=[
        ("280 to the nearest 100", "300"),
        ("527 to the nearest 100", "500"),
        ("650 to the nearest 100", "700"),
        ("1384 to the nearest 100", "1400"),
        ("2961 to the nearest 100", "3000"),
        ("4049 to the nearest 100", "4000"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- The tens digit decides.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "The worked example rounds down, so students see both directions.",
        "749 is the trap: the 9 ones do not matter - only the tens digit, 4.",
        "2961 crosses a thousand: between 2900 and 3000.",
    ],
)


# ======================================================================================
# Launch - four trays of biscuits
# ======================================================================================

def launch(prs):
    def draw(sl):
        rows = AL.array(sl, 1.10, 2.35, 4, 6, dot=0.42, gap=0.16)
        labels = [textbox(sl, 4.70, 2.35 + r * 0.58, 1.40, 0.42, "tray %d" % (r + 1),
                          size=16, bold=True, color=CHALK) for r in range(4)]
        return [
            AL.flat(rows) + labels,
            capture(sl, lambda: [sentence(sl, 1.10, 4.85, 5.20, "6 + 6 + 6 + 6 = 24",
                                          size=28)]),
            capture(sl, lambda: WP.bar_shapes(WP.group_bar(
                sl, 6.90, 2.55, 5.50, 4, 6, 24, hide="total", h=0.62, size=24,
                each_label="4 equal groups of 6"))),
            capture(sl, lambda: [sentence(sl, 6.90, 4.85, 5.50, "4 × 6 = 24", size=32,
                                          color=GREEN)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.80, 6.05, 11.90,
                "Equal groups and the total is missing: multiply.", size=20, h=0.66)),
        ]

    return built(
        prs, "Four Trays of Biscuits", "materials", draw,
        [
            "SAY:",
            "- Four trays of biscuits. 6 biscuits on each tray. How many biscuits?",
            "- Here is an array: 4 rows of 6. Count with me in sixes: 6, 12, 18, 24.",
            "- As repeated addition: 6 plus 6 plus 6 plus 6 is 24.",
            "- Now the bar: the whole is cut into 4 equal groups of 6.",
            "- Equal groups, and the total is missing. We multiply: 4 times 6 is 24.",
            "- Turn and tell: how is this bar different from yesterday's bar?",
            "",
            "DO:",
            "- Pairs build 4 rows of 6 with counters as the slide builds.",
            "- Cold call two pairs. Expect: the parts are all the same size.",
            "",
            "CLICK 1 - the array, 4 rows of 6.",
            "CLICK 2 - repeated addition.",
            "CLICK 3 - the equal-groups bar.",
            "CLICK 4 - the multiplication sentence.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Four trays of 6 is the VC2M2N05 elaboration's own example, pitched at",
            "Level 2 so everyone can join in. The VC2M3N05 elaborations mention",
            "First Nations cultural stories about caring for Country, such as turtle",
            "egg gathering, as a context for multiplying. A local example from a",
            "respected source (ask your Koorie Engagement Support Officer) can open",
            "the lesson instead - never invent one.",
        ],
        prompt="4 trays. 6 biscuits on each tray. How many biscuits?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_groups(sl, cx, top, cw, ch):
    groups = WP.circles(sl, cx - 1.75, top + 0.40, 3, 4, d=1.05, dot=0.20, gap=0.30,
                        per_row=2)
    del groups
    textbox(sl, cx - 2.10, top + 1.70, 4.20, 0.36, "3 groups of 4 = 12", size=18,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_times(sl, cx, top, cw, ch):
    WP.compare_bars(sl, cx - 2.15, top + 0.40, 4.30, "Ana", "Max", 5, 3, hide=None,
                    h=0.46, size=18, name_w=0.90)
    textbox(sl, cx - 2.10, top + 1.70, 4.20, 0.36, "3 times as many as 5", size=18,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Equal groups. Groups with the same number in each.",
    "- Times as many. 3 times as many means 3 groups of that amount.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word so the picture sticks.",
    "",
    "TEACHER NOTES:",
    "Both come from the descriptors: equal grouping (VC2M2N05) and comparison",
    "problems such as 4 times as many books (VC2M4N09 elaboration).",
]


def vocab_groups(prs):
    def example(sl, x, y, w, h):
        WP.circles(sl, x + 0.35, y + 0.25, 4, 3, d=1.05, dot=0.20, gap=0.18,
                   per_row=3)
        sentence(sl, x + 0.35, y + 1.75, 4.80, "4 × 3 = 12", size=30)

    def nonexample(sl, x, y, w, h):
        for i, per in enumerate((3, 5, 2, 4)):
            WP.circles(sl, x + 0.35 + i * 1.23, y + 0.25, 1, per, d=1.05, dot=0.20,
                       gap=0.18, per_row=3)
        sentence(sl, x + 0.35, y + 1.75, 4.80, "4 × 3 = ?", size=30, color=RED)

    return vocab_card(
        prs, "Equal Groups",
        "Groups that all have the same number in them. Equal groups let us multiply.",
        ["4 groups, 3 in each.", "4 × 3 = 12."],
        ["3, 5, 2 and 4 are not equal.", "We cannot multiply. We add."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Equal groups. Say it with me.",
            "- 4 groups, and every group has 3. We can multiply: 4 times 3 is 12.",
            "- Non-example: 4 groups, but they hold 3, 5, 2 and 4. Not equal, so we",
            "  cannot use 4 times 3. We would have to add them.",
            "",
            "DO:",
            "- Ask: what would make the non-example equal groups? Turn and tell,",
            "  then cold call.",
            "",
            "WATCH FOR:",
            "- Students who multiply the number of groups by any one group.",
        ])


def vocab_times(prs):
    def example(sl, x, y, w, h):
        WP.compare_bars(sl, x + 0.10, y + 0.25, 5.10, "Sam", "Mia", 16, 3,
                        hide=None, h=0.50, size=20, name_w=0.85)
        sentence(sl, x + 0.35, y + 1.75, 4.80, "3 × 16 = 48", size=30)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.20, 5.00, 1.10,
                ["Sam has 16 shells.", "Mia has 3 times as many."], size=20,
                color=CHALK)
        sentence(sl, x + 0.35, y + 1.75, 4.80, "16 + 3 = 19", size=30, color=RED)

    return vocab_card(
        prs, "Times as Many",
        "3 times as many means 3 groups of that amount. We multiply.",
        ["Mia has 3 groups of 16.", "3 × 16 = 48 shells."],
        ["3 was added, not multiplied.", "19 is only 3 more than 16."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Times as many. Say it with me.",
            "- Sam has 16 shells. Mia has 3 times as many - that is 3 lots of 16.",
            "- Non-example: this student added 3. That gives 3 MORE, not 3 TIMES",
            "  as many.",
            "",
            "DO:",
            "- Ask: in the bar, which bar is Mia's? How do you know? Cold call:",
            "  I know because ...",
            "",
            "WATCH FOR:",
            "- Students who add the times number. It is the most common error.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    return WP.problem_slide(
        prs, "I Do: The Tomato Farm", "teacher",
        "A tomato farm has 6 rows. Each row has 48 plants. How many plants are "
        "there?",
        lambda sl: WP.bar_shapes(WP.group_bar(sl, 0.75, 2.42, 5.20, 6, 48, 288,
                                              hide="total", h=0.46, size=18,
                                              each_label="6 equal rows of 48")),
        "6 × 48 = %s" % BOX,
        dict(kind="cols", top=48, bottom=6, op="×"),
        [
            {"ring": 2, "ans": (2, "8"), "above": {1: "4"},
             "flag": "Rename 4 tens",
             "text": "Solve it. Ones: 8 × 6 = 48. Write 8. Rename 4 tens."},
            {"ring": 1, "ans": [(1, "8"), (0, "2")],
             "flag": "28 tens = 2 hundreds, 8 tens",
             "text": "Tens: 4 × 6 = 24 tens. Add the 4 renamed: 28 tens. Write 28."},
            {"text": "Check: 6 × 50 = 300. 288 is close to 300."},
        ],
        "Answer it: there are 288 tomato plants.",
        [
            "SAY:",
            "- Read it with me. A tomato farm has 6 rows...",
            "- Draw it. 6 equal rows, 48 in each. The total is missing.",
            "- Write it. Equal groups, total missing: multiply. 6 times 48.",
            "- Solve it in columns. Ones: 8 times 6 is 48. Write 8, rename 4 tens.",
            "- Tens: 4 tens times 6 is 24 tens. Plus the 4 renamed tens is 28 tens.",
            "  28 tens is 2 hundreds and 8 tens.",
            "- Check: 6 times 50 is 300. 288 is close.",
            "- Answer it: there are 288 tomato plants.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Are the groups equal? Yes, every row has 48. So I can multiply.",
            "- Did I add the renamed tens AFTER multiplying? Yes - multiply first,",
            "  then add the renamed 4.",
            "",
            "CHECK (mid-model): before click 4 - boards: 4 tens times 6, plus 4",
            "tens. Write it... chin it... show me. Expect 28 tens.",
            "",
            "CLICK 1 - draw it: 6 equal groups, total missing.",
            "CLICK 2 - write it: the number sentence and the columns.",
            "CLICK 3 - the ones, rename 4 tens.",
            "CLICK 4 - the tens, add the renamed tens.",
            "CLICK 5 - the estimate check.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "4 tomato plants with 6 tomatoes is the VC2M3N08 elaboration; here it",
            "is scaled to Week 4's 2-digit by 1-digit column method. Criterion 2.",
        ],
    )


def i_do_2(prs):
    return WP.problem_slide(
        prs, "I Do: Times as Many Books", "teacher",
        "Ariana read 16 books for the readathon. Maryam read 4 times as many. "
        "How many books did Maryam read?",
        lambda sl: WP.bar_shapes(WP.compare_bars(sl, 0.60, 2.42, 5.50, "Ariana",
                                                 "Maryam", 16, 4, h=0.46, size=18,
                                                 name_w=1.15)),
        "4 × 16 = %s" % BOX,
        dict(kind="cols", top=16, bottom=4, op="×"),
        [
            {"ring": 2, "ans": (2, "4"), "above": {1: "2"},
             "flag": "Rename 2 tens",
             "text": "Solve it. Ones: 6 × 4 = 24. Write 4. Rename 2 tens."},
            {"ring": 1, "ans": (1, "6"),
             "text": "Tens: 1 × 4 = 4 tens. Add the 2 renamed: 6 tens."},
            {"text": "Check: 4 × 10 = 40 and 4 × 6 = 24. 40 + 24 = 64."},
        ],
        "Answer it: Maryam read 64 books.",
        [
            "SAY:",
            "- Read it with me. Ariana read 16 books...",
            "- Draw it. Ariana's bar is one box of 16. Maryam read 4 times as",
            "  many, so her bar is 4 boxes of 16. Her total is missing.",
            "- Write it. 4 times as many means 4 groups of 16. 4 times 16.",
            "- Ones: 6 times 4 is 24. Write 4, rename 2 tens.",
            "- Tens: 1 ten times 4 is 4 tens, plus 2 renamed is 6 tens. 64.",
            "- Check another way: 4 times 10 is 40, 4 times 6 is 24. 40 and 24 is",
            "  64. Same answer.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Times as many: is this adding 4? No - it is 4 lots of 16.",
            "- Does 64 make sense? Maryam read lots more than Ariana. Yes.",
            "",
            "CHECK (mid-model): before click 2 - turn and tell: which bar is",
            "longer, and how many boxes? Expect Maryam's, 4 boxes.",
            "",
            "CLICK 1 - draw it: the comparison bars.",
            "CLICK 2 - write it: the number sentence and the columns.",
            "CLICK 3 - the ones, rename 2 tens.",
            "CLICK 4 - the tens.",
            "CLICK 5 - the check by partitioning.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "This is the VC2M4N09 elaboration's own problem, worked the way it",
            "suggests (4 x 10 = 40 and 4 x 6 = 24). Success criterion 2.",
        ],
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "37 + 5 = %s" % BOX), ("B", "37 × 5 = %s" % BOX),
               ("C", "37 - 5 = %s" % BOX), ("D", "37 ÷ 5 = %s" % BOX)]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=24)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + WP.bar_shapes(WP.compare_bars(sl, 0.80, 3.55, 6.60, "bus",
                                                    "train", 37, 5, h=0.46,
                                                    size=18, name_w=0.95))),
            capture(sl, lambda: V.answer_banner(sl, 7.80, 3.50, 4.60,
                                                "B: 37 × 5 = 185", size=24, h=0.62)
                    + [textbox(sl, 7.80, 4.22, 4.60, 0.80,
                               ["5 times as many is 5 groups", "of 37: multiply."],
                               size=17, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which number sentence matches?",
        "A bus holds 37 people. A train holds 5 times as many. How many does the "
        "train hold?",
        draw,
        "Adding the times number",
        "Students who choose A read 5 times as many as 5 more. But the train is 5 "
        "whole buses: 37 + 37 + 37 + 37 + 37. Draw the comparison bar - the train's "
        "bar is 5 boxes of 37, so multiply.",
        [
            "SAY:",
            "- A bus holds 37 people. A train holds 5 times as many.",
            "- Which number sentence matches? Draw the bars on your board first.",
            "- Show me A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option and the comparison bars.",
            "CLICK 2 - the number sentence and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know it is times because ...",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        rows = AL.array(sl, 1.10, 2.40, 3, 5, dot=0.46, gap=0.18)
        del rows
        WP.group_bar(sl, 5.20, 2.50, 6.80, 3, 5, 15, hide="total", h=0.62, size=24,
                     each_label="3 bags, 5 in each")
        textbox(sl, 0.95, 4.35, 11.40, 1.60,
                ["3 bags with 5 in each: equal groups.",
                 "I see 2 fives, which is 10, and 5 more, which makes 15.",
                 "5 + 5 + 5 = 15, so 3 × 5 = 15."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "There are 15 apples.", size=26,
                        h=0.66)

    return reteach(
        prs, "Equal Groups With an Array",
        "3 bags. 5 apples in each bag. How many apples?",
        draw,
        [
            "SAY:",
            "- 3 bags, 5 apples in each. Every bag is the same: equal groups.",
            "- The array shows 3 rows of 5. I see 2 fives - that is 10 - and 5",
            "  more makes 15.",
            "- So 3 times 5 is 15.",
            "",
            "DO:",
            "- Students make 3 rows of 5 with counters.",
            "- Try next on boards: 4 packs of 6 juice boxes. Expect 4 x 6 = 24.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return WP.problem_slide(
        prs, "We Do: Boxes of Pencils", "turntalk",
        "Each box holds 24 pencils. The school buys 7 boxes. How many pencils is "
        "that?",
        lambda sl: WP.bar_shapes(WP.group_bar(sl, 0.75, 2.42, 5.20, 7, 24, 168,
                                              hide="total", h=0.46, size=16,
                                              each_label="7 boxes of 24")),
        "7 × 24 = %s" % BOX,
        dict(kind="cols", top=24, bottom=7, op="×"),
        [
            {"ring": 2, "ans": (2, "8"), "above": {1: "2"},
             "flag": "Rename 2 tens",
             "text": "Boards: the ones. 4 × 7 = 28. Write 8. Rename 2 tens."},
            {"ring": 1, "ans": [(1, "6"), (0, "1")],
             "text": "Boards: the tens. 2 × 7 = 14 tens, + 2 renamed = 16 tens."},
            {"text": "Check: 7 × 20 = 140 and 7 × 25 = 175. 168 is between."},
        ],
        "Answer it: the school buys 168 pencils.",
        [
            "SAY:",
            "- Read it with me. Each box holds 24 pencils...",
            "- I will draw it: 7 equal boxes of 24. The total is missing.",
            "- Your turn: write the number sentence. Write it... chin it... show me.",
            "- Now solve the ones. Write it... chin it... show me.",
            "- Now the tens. Remember the renamed tens. Write it... chin it...",
            "  show me.",
            "- Answer it: turn and tell your partner the answer sentence.",
            "",
            "DO:",
            "- After the tens, cold call: How do you know it is 16 tens? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... tens because ...",
            "",
            "CLICK 1 - the teacher draws the bar.",
            "BEFORE CLICK 2 - boards: the number sentence. Expect 7 x 24 = box.",
            "CLICK 2 - the number sentence and the columns.",
            "BEFORE CLICK 3 - boards: the ones.",
            "CLICK 3 - the ones, rename 2 tens.",
            "BEFORE CLICK 4 - boards: the tens.",
            "CLICK 4 - the tens, with the renamed tens.",
            "CLICK 5 - the estimate check.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Faded worked example. Boards showing 148 forgot to add the renamed",
            "2 tens - re-model with the area model (re-teach 2).",
        ],
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "$142"), ("B", "$182"), ("C", "$1442"), ("D", "$33")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=30)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + [s for k in ("frame", "labels", "products") for s in
                       VA.area_model(sl, 1.60, 3.85, 5.20, 1.25, 20, 6, 7, size=19)[k]]),
            capture(sl, lambda: V.answer_banner(sl, 7.60, 3.70, 4.80,
                                                "B: 140 + 42 = $182", size=24, h=0.62)
                    + [textbox(sl, 7.60, 4.42, 4.80, 0.80,
                               ["In columns: 6 × 7 = 42, rename 4 tens.",
                                "2 × 7 = 14 tens, + 4 = 18 tens."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "How much for 7 tickets?",
        "A ticket costs $26. How much do 7 tickets cost? Show me A, B, C or D.",
        draw,
        "Forgetting the renamed tens",
        "Students who choose A multiply 6 x 7 = 42, write the 2 and rename 4 tens - "
        "then never add the 4 tens. C writes 14 and 42 side by side. Say: multiply "
        "the tens, then add the renamed tens.",
        [
            "SAY:",
            "- A ticket costs 26 dollars. How much for 7 tickets?",
            "- Draw it, write it, solve it on your board. Then choose the letter.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Cs.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "D added 26 and 7: the times-as-many error from Hinge 1, in a new story.",
            "",
            "CLICK 1 - the correct option and the area model: 140 and 42.",
            "CLICK 2 - the total, and the column method.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        parts = VA.area_model(sl, 1.60, 2.65, 6.00, 1.50, 10, 8, 4, size=22)
        del parts
        textbox(sl, 8.20, 2.40, 4.40, 1.90,
                ["Double double:", "18 doubled is 36.", "36 doubled is 72."],
                size=21, bold=True, color=BLUE, space_after=6)
        textbox(sl, 0.95, 4.45, 11.40, 1.40,
                ["Split 18 into 10 and 8. 10 × 4 = 40. 8 × 4 = 32.",
                 "Add the parts: 40 + 32 = 72."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "18 × 4 = 72", size=26, h=0.66)

    return reteach(
        prs, "Split Into Tens and Ones",
        "4 boxes of 18 crayons. How many crayons?",
        draw,
        [
            "SAY:",
            "- 4 boxes of 18. Split 18 into 10 and 8.",
            "- 10 times 4 is 40. 8 times 4 is 32. 40 and 32 is 72.",
            "- Another way: double 18 is 36, double again is 72. Times 4 is double",
            "  double.",
            "- In columns, the 32 is the 3 tens we rename.",
            "",
            "DO:",
            "- Students draw the area model on boards.",
            "- Try next: 16 x 4. Expect 40 + 24 = 64.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_array(sl, x, y, w, h):
    AL.array(sl, x + 0.10, y + 0.02, 3, 4, dot=0.20, gap=0.07)
    textbox(sl, x + 1.25, y, w - 1.25, 0.60,
            ["3 bags, 4 in each.", "4 + 4 + 4 = 12"], size=13, bold=True,
            color=CHALK)
    textbox(sl, x + 1.25, y + 0.62, w - 1.25, 0.28, "3 × 4 = 12 apples", size=13,
            bold=True, color=GREEN)


def _example(bar_fn, sentence_text, answer_text, cols):
    def draw(sl, x, y, w, h):
        bar_fn(sl, x, y)
        textbox(sl, x, y + 0.48, 2.30, 0.22, sentence_text, size=13, bold=True,
                color=BLUE)
        textbox(sl, x, y + 0.67, 2.30, 0.22, answer_text, size=12, bold=True,
                color=GREEN)
        mini_cols(sl, x + w - WP.cols_size(0.27)[0] + 0.17, y - 0.04, cols["top"],
                  cols["bottom"], "×", answer=cols["answer"], above=cols["above"],
                  scale=0.27)
    return draw


PART = {"ex_h": 1.30, "q_size": 13, "a_size": 14, "a_dy": 0.42, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, draw the groups.", "Next, add or skip count.",
                "Then, write the × sentence."],
         worked=_ex_array,
         questions=[("5 bags with 4 apples in each. How many apples?",
                     "5 × 4 = 20"),
                    ("3 trays with 8 muffins on each. How many muffins?",
                     "3 × 8 = 24"),
                    ("9 kids have 2 shoes each. How many shoes?", "9 × 2 = 18")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, draw equal groups.", "Next, write the × sentence.",
                "Then, solve in columns."],
         worked=_example(lambda sl, x, y: WP.group_bar(sl, x + 0.02, y + 0.02, 2.05,
                                                       3, 26, 78, hide="total",
                                                       h=0.20, size=10),
                         "3 × 26 = 78", "78 in all",
                         dict(top=26, bottom=3, answer=78, above={1: "1"})),
         questions=[("A box holds 36 eggs. How many eggs in 4 boxes?",
                     "4 × 36 = 144"),
                    ("7 buses each carry 45 people. How many people?",
                     "7 × 45 = 315"),
                    ("8 plants each have 26 tomatoes. How many tomatoes?",
                     "8 × 26 = 208")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, draw both bars.", "Next, count the boxes: ×.",
                "Then, solve in columns."],
         worked=_example(lambda sl, x, y: WP.compare_bars(sl, x, y, 2.30, "A", "B",
                                                          17, 4, h=0.12, size=8,
                                                          name_w=0.30),
                         "4 × 17 = 68", "B has 68",
                         dict(top=17, bottom=4, answer=68, above={1: "2"})),
         questions=[("Ben has 18 cards. Tia has 3 times as many. How many has Tia?",
                     "3 × 18 = 54"),
                    ("A pup is 23 cm tall. A horse is 6 times as tall. How tall is the horse?",
                     "6 × 23 = 138 cm"),
                    ("A big pack has 7 times as many stickers as a small pack of "
                     "15. How many?", "7 × 15 = 105")], q_size=12),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Equal Groups", YOU_DO_PARTS,
        top_line="Grid book. For each one: draw it, write the × sentence, solve it, "
                 "answer it.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Draw the equal groups, write the times sentence, then solve.",
            "- Part 3 is times as many. Draw both bars first.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 2.",
            "- Counters on the tables for Part 1.",
            "- Print the Enabling Scaffold for anyone who needs the groups drawn.",
            "- Feedback names the step: You added the renamed tens after you",
            "  multiplied - that is why your answer is right.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 20  (b) 24  (c) 18.",
            "Part 2: (d) 144  (e) 315  (f) 208 - (f) has a zero in the tens.",
            "Part 3: (g) 54  (h) 138  (i) 105 - (i) has a zero in the tens.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (f) 26 x 8: 2 x 8 = 16 tens, plus the 4 renamed is 20 tens. Students",
            "  who write 168 forgot the renamed tens. 20 tens is 2 hundreds, 0 tens.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.34, "5 scooters cost $96 each. Total?", size=16,
            bold=True, color=BLACK)
    WP.group_bar(sl, x + 0.05, y + 0.50, 4.80, 5, 96, 480, hide="total", h=0.36,
                 size=14)
    textbox(sl, x, y + 1.38, w, 1.40,
            ["$96 is close to $100.", "5 × $100 = $500",
             "That is 5 × $4 = $20 too much.", "$500 - $20 = $480"],
            size=15, bold=True, color=BLUE, space_after=2)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, round to a friendly number.",
         "Next, multiply the friendly number.",
         "Then, take off the extra."],
        _ex_extension,
        [
            ("6 bikes cost $98 each. Use the rounding trick. What is the total?",
             "6 × $100 = $600,  $600 - $12 = $588"),
            ("4 bags of dog food cost $49 each. Use the trick. What is the total?",
             "4 × $50 = $200,  $200 - $4 = $196"),
            ("Is $500 enough for 7 helmets at $69 each? Use the trick. How much "
             "is left?",
             "7 × $70 = $490, $490 - $7 = $483. Yes, $17 left"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- The worked example shows a trick: round to a friendly number, then",
            "  take off the extra.",
            "- (k) uses the trick. (l) uses it, then compares with the budget.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 588 dollars - 6 x 2 dollars too much is 12.",
            "(k) 196 dollars - 4 x 1 dollar too much. (l) 483 dollars, so yes,",
            "with 17 dollars left. Level 5 VC2M5N06 (larger numbers, checking),",
            "VC2M5N09 (financial planning) and the VC2M4N09 scooter elaboration.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (j), students who take off 2 dollars instead of 12. Ask: how many",
            "  bikes were each 2 dollars too much?",
        ],
        blurb="Level 5: friendly numbers",
        worked_heading="Worked example - the rounding trick",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Number: Equal Groups and Times as Many",
    header_notes=[
        "SAY:",
        "- Yesterday we joined and took away. Today the groups are all equal.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 8, Session 2 of 4. Same routine as Session 1 - read, draw,",
        "write, solve, answer - with a new bar: equal groups, and the comparison",
        "bar for times as many.",
        "",
        "PRIOR KNOWLEDGE: 2-digit by 1-digit column multiplication (Week 4) and",
        "times tables. Counters on the tables for the Launch and Part 1.",
        "",
        "TIMING (about 58 of 60 min): Review + Do Now 5, Fluency 7, Launch +",
        "Our Week 5, LI/SC + vocab 5, I Do 6, Hinge 3, I Do + We Do 9, Hinge 3,",
        "Your Turn 12, Exit + Reflect 3. Short of time: skip the Do Now, take the",
        "vocab cards in 1 minute each, and keep Your Turn to Parts 1 and 2.",
        "",
        "DECISION POINTS: Hinge 1 (times as many is multiply), Hinge 2 (renamed",
        "tens), Exit Ticket.",
    ],
    review_focus="Shape: Name the 3D Object",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Naming 3D objects.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from Week 5, then a two-item Do Now from Session 1.",
        "About 5 minutes in all.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Four Trays of Biscuits",
    launch_materials="Counters, about 30 per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch, counters out. Build it with me.",
        "",
        "DO:",
        "- About 30 counters per pair.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 2)),
    intention="We are learning to solve equal groups and times as many problems "
              "by multiplying in columns.",
    criteria=["use an array or repeated addition, like 4 × 6.",
              "write a × sentence for equal groups or times as many.",
              "multiply in columns, like 6 × 48, and answer in a sentence."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: lots of real things come in equal groups - packs,",
        "  rows, teams, boxes.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is Level 2 (arrays and repeated addition). Criterion 2 is",
        "today's new move. Criterion 3 is the Week 4 column method in a story.",
    ],
    word_a="Equal groups",
    word_b="Times as many",
    mini_a=mini_groups,
    mini_b=mini_times,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_groups,
    vocab_b=vocab_times,
    explore_title="Equal Groups and Times as Many",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) for students who need the",
        "  groups drawn. The Extension is optional paper for early finishers.",
        "- Keep counters on the tables.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Draw it first.",
    exit_questions=("A crate holds 47 apples. How many apples in 5 crates?",
                    "Zara read 14 books. Ali read 3 times as many. Ali wrote "
                    "14 + 3 = 17. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: draw it, write the times sentence, solve it.",
        "- Question 2: find Ali's mistake and fix it.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 5 x 47 = 235 apples. Ali added 3; 3 times as many is",
        "3 x 14 = 42 books.",
        "",
        "SORT THE BOARDS for next session:",
        "- Question 1 wrong: tomorrow's Do Now item 2 is the same renamed-tens",
        "  error - sit with these students for it.",
        "- Question 2 wrong: note for a Session 4 teacher table (choosing the",
        "  operation).",
    ],
    reflect_criteria=["I can use an array or repeated addition.",
                      "I can write a × sentence for equal groups.",
                      "I can multiply in columns and answer in a sentence."],
    reflect_question="Turn and talk: how do you know a story needs ×? What will you "
                     "check next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how do you know a story needs times?",
        "  What will you check next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: equal groups and the total is missing. Tomorrow we run the",
        "same bar backwards - the total is known and we share it.",
    ],
)
