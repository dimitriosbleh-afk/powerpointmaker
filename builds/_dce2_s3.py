"""
DCE MODEL EXAMPLE - Grade 2 Session 3: The Party Planner.

An explicitly taught problem-solving lesson (the Grade 2 planner ran it as an
open rich task). The teacher models planning one part of a class party; the
class plans more parts together; students finish the plan.

Core: VC2M2N06 (including money transactions), VC2M2A03 (doubling and halving
for the 2s), VC2M2N05. Floor: VC2M1N06. Ceiling: VC2M3N08 (financial
contexts), VC2M3A03 (5s and 10s facts).
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _catch_lib as L
import _frac_vis as V
import _dce2 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

DOTS = G.dots_row


# ======================================================================================
# Daily Review - time; Do Now - Sessions 1 and 2
# ======================================================================================

def _clock(h, m):
    def draw(sl, x, y, w, h_):
        L.clock_face(sl, x + 0.75, y + 0.52, 0.50, h, m, marks="fives")
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: What Time Is It?",
        "Read the clock. Write the time on your whiteboard.",
        [
            {"q": "What time is it?", "a": "3 o'clock", "draw": _clock(3, 0)},
            {"q": "What time is it?", "a": "half past 7", "draw": _clock(7, 30)},
            {"q": "What time is it?", "a": "quarter past 4", "draw": _clock(4, 15)},
            {"q": "What time is it?", "a": "quarter to 10", "draw": _clock(9, 45)},
        ],
        "Telling the time: o'clock, half past, quarter past and quarter to.",
        ["Quarter to 10 read as quarter to 9: the hour hand is nearly at 10.",
         "Ask: which number is the hour hand walking towards?"])


def do_now(prs):
    return G.do_now(
        prs, "Steps and Operations",
        [
            {"q": "2 bags of 4 apples. We eat 3. How many are left?",
             "a": "8, then 5"},
            {"q": "Mia says 20 shared between 4 is 20 - 4 = 16. Fix it.",
             "a": "divide: 20 ÷ 4 = 5"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - step 1: 2 x 4 = 8. Step 2: 8 - 3 = 5.",
            "CLICK 2 - sharing is divide, not take away: 20 divided by 4 is 5.",
            "",
            "TEACHER NOTES:",
            "Item 1 is Session 2 (two steps). Item 2 is the Session 1 hinge error.",
        ])


# ======================================================================================
# Number Fluency - multiplication: arrays
# ======================================================================================

FLUENCY_MODEL = dict(
    title="I Do: 3 Rows of 4",
    base=G.margins("Multiplication"),
    steps=[
        ("Row 1", "Q1: 3 rows of 4. Draw the first row: 4 dots.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 4)),
        ("Rows 2, 3", "Draw 2 more rows of 4, lined up underneath.",
         DOTS(3, 1, 4) + DOTS(4, 1, 4)),
        ("Count", "Count by 4s, one row at a time: 4, 8, 12.",
         [("t", 2, 6, "4", {"color": RED}), ("t", 3, 6, "8", {"color": RED}),
          ("t", 4, 6, "12", {"span": 2, "color": RED})]),
        ("Write", "Write it: 4 + 4 + 4 = 12 and 3 x 4 = 12.",
         cells(6, 1, "4+4+4=12") + [("box", 6, 7, 8)]
         + cells(7, 1, "3x4=12") + [("box", 7, 5, 6)]),
    ],
    notes=[
        "SAY:",
        "- An array is rows with the same number in every row.",
        "- 3 rows of 4: I draw 4 dots, then 4 more underneath, then 4 more.",
        "- I count by the row: 4, 8, 12.",
        "- I write it two ways: 4 plus 4 plus 4 is 12, and 3 times 4 is 12.",
        "",
        "DO:",
        "- Run your finger along each row as you count.",
        "",
        "CLICK 1 - the first row of 4.",
        "CLICK 2 - rows 2 and 3.",
        "CLICK 3 - count by 4s.",
        "CLICK 4 - write it two ways.",
        "",
        "TEACHER NOTES:",
        "Arrays have no renaming. Repeated addition (VC2M2A04) first, then the",
        "times sentence.",
        "",
        "ANIMATION: 4 clicks reveal the steps in order.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 4 Rows of 5",
    base=G.margins("Multiplication"),
    steps=[
        ("Rows", "Draw 4 rows of 5 dots, lined up.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 5) + DOTS(3, 1, 5) + DOTS(4, 1, 5)
         + DOTS(5, 1, 5)),
        ("Count", "Count by 5s: 5, 10, 15, 20.",
         [("t", 2, 7, "5", {"color": RED}), ("t", 3, 7, "10", {"span": 2, "color": RED}),
          ("t", 4, 7, "15", {"span": 2, "color": RED}),
          ("t", 5, 7, "20", {"span": 2, "color": RED})]),
        ("Write", "5 + 5 + 5 + 5 = 20. 4 x 5 = 20.",
         cells(7, 1, "4x5=20") + [("box", 7, 5, 6)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. 4 rows of 5 on your whiteboard.",
        "- Count by the row, then write the times sentence.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - the 4 rows.",
        "CLICK 2 - count by 5s.",
        "CLICK 3 - 4 x 5 = 20.",
        "",
        "WATCH FOR:",
        "- 9: added 4 and 5. Count the dots in one row - that is the jump.",
        "",
        "ANIMATION: 3 clicks reveal the steps in order.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Arrays",
    worked_steps=[
        ("", "", DOTS(0, 1, 5) + DOTS(1, 1, 5)),
        ("", "", [("t", 0, 7, "5", {"color": RED}),
                  ("t", 1, 7, "10", {"span": 2, "color": RED})]),
        ("", "", cells(3, 1, "5+5=10") + [("box", 3, 5, 6)]
         + cells(4, 1, "2x5=10") + [("box", 4, 5, 6)]),
    ],
    caption="2 rows of 5 = 10",
    hints=["Same number in every row.", "Count by the row: 5, 10.",
           "Write the add and the times."],
    questions=[("2 rows of 3", "6"), ("3 rows of 2", "6"), ("2 rows of 5", "10"),
               ("3 rows of 5", "15"), ("4 rows of 3", "12"), ("5 rows of 4", "20")],
    note_lines=[
        "SAY:",
        "- On whiteboards. Draw each array, count by the row, write it two ways.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 when done.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Questions 1 and 2 are the same total turned around (commutative).",
    ],
)


# ======================================================================================
# Launch - our class party
# ======================================================================================

FACTS = ["24 children are coming.", "Each child gets 2 cupcakes.",
         "Children sit at tables of 4.", "We have $20 to spend."]


def launch(prs):
    def draw(sl):
        steps = []
        for i, fact in enumerate(FACTS):
            y = 2.10 + i * 0.92
            steps.append(capture(sl, lambda y=y, fact=fact, i=i: G.op_chip(
                sl, 0.80, y + 0.08, str(i + 1), 0.62, fill=ORANGE) + [textbox(
                sl, 1.65, y, 6.60, 0.80, fact, size=24, bold=True, color=BLACK,
                anchor=G.MSO_ANCHOR.MIDDLE)]))
        steps.append(capture(sl, lambda: [textbox(
            sl, 8.40, 2.30, 4.40, 2.60,
            ["Questions to plan:", "How many cupcakes?", "How many tables?",
             "What can we buy?"], size=21, bold=True, color=BLUE, space_after=6)]))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.60, 6.05, 12.15, "Planning a party uses all four operations.",
            size=21, h=0.60)))
        return steps

    return G.built(
        prs, "Our Class Party", "turntalk", draw,
        [
            "SAY:",
            "- We are planning a class party. Here are the facts.",
            "- Turn and tell: what do we need to work out before the party?",
            "",
            "DO:",
            "- Cold call two pairs. Expect: how many cupcakes, how many tables,",
            "  what we can buy.",
            "",
            "CLICK 1 - 24 children.",
            "CLICK 2 - 2 cupcakes each.",
            "CLICK 3 - tables of 4.",
            "CLICK 4 - $20 to spend.",
            "CLICK 5 - the questions to plan.",
            "CLICK 6 - today's big idea.",
            "",
            "TEACHER NOTES:",
            "If your class has a real end-of-year party, use its real numbers.",
        ],
        prompt="The facts for our party.")


# ======================================================================================
# Vocabulary - array, double
# ======================================================================================

def mini_array(sl, cx, top, cw, ch):
    G.array(sl, cx - 0.80, top + 0.45, 3, 4, dot=0.28, gap=0.14)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "equal rows", size=15, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER)


def mini_double(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.00, top + 0.60, 4.00, 0.80, "24 + 24 = 48", size=28, bold=True,
            color=BLACK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "the same number twice", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Array: rows with the same number in every row.",
    "- Double: add the same number again. Double 24 is 48.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "Array from VC2M2N05; double from VC2M2A03 (doubling and halving).",
]


def vocab_array(prs):
    def example(sl, x, y, w, h):
        G.array(sl, x + 1.20, y + 0.40, 3, 5, dot=0.42, gap=0.22)
        textbox(sl, x + 0.30, y + 2.20, 4.80, 0.50, "3 rows of 5 = 15", size=22,
                bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        G.array(sl, x + 1.20, y + 0.40, 1, 5, dot=0.42, gap=0.22)
        G.array(sl, x + 1.20, y + 1.04, 1, 3, dot=0.42, gap=0.22)
        G.array(sl, x + 1.20, y + 1.68, 1, 4, dot=0.42, gap=0.22)
        textbox(sl, x + 0.30, y + 2.20, 4.80, 0.50, "5, 3, 4: not equal rows",
                size=22, bold=True, color=RED)

    return G.vocab(
        prs, "Array",
        "An array is rows with the same number in every row.",
        ["Every row has 5.", "Count by the row: 5, 10, 15."],
        ["The rows are different.", "We cannot count by the row."],
        example, nonexample,
        ["An array has the same number in every row.",
         "Example: 3 rows of 5 is 15. Non-example: rows of 5, 3 and 4."],
        "Ask: how could we fix the non-example? Turn and tell. Expect: 5 in every "
        "row.")


def vocab_double(prs):
    def example(sl, x, y, w, h):
        a = G.tens_ones(sl, x + 0.50, y + 0.30, 2, 4, unit=0.32)
        b = G.tens_ones(sl, x + 2.90, y + 0.30, 2, 4, unit=0.32)
        del a, b
        textbox(sl, x + 0.30, y + 1.70, 4.80, 0.50, "double 24 = 24 + 24 = 48",
                size=20, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        G.tens_ones(sl, x + 0.50, y + 0.30, 2, 4, unit=0.32)
        G.tens_ones(sl, x + 2.90, y + 0.30, 0, 2, unit=0.32, colour=RED)
        textbox(sl, x + 0.30, y + 1.70, 4.80, 0.50, "24 + 2 = 26 is not double",
                size=20, bold=True, color=RED)

    return G.vocab(
        prs, "Double",
        "To double a number, add the same number again.",
        ["Two lots of 24 is 48."], ["Adding 2 is not doubling."],
        example, nonexample,
        ["Double means two lots of the same number.",
         "Example: double 24 is 24 plus 24, 48. Non-example: 24 plus 2 is 26."],
        "Ask: double 15? Boards. Write it... chin it... show me. Expect 30.")


# ======================================================================================
# I Do - how many cupcakes?
# ======================================================================================

def i_do(prs):
    def draw(sl):
        G.story_card(sl, "24 children. Each child gets 2 cupcakes. How many "
                         "cupcakes do we need?")

        def pic():
            a = G.tens_ones(sl, 7.10, 2.75, 2, 4, unit=0.34)
            b = G.tens_ones(sl, 9.80, 2.75, 2, 4, unit=0.34)
            return (a["tens"] + a["ones"] + b["tens"] + b["ones"]
                    + [textbox(sl, 7.10, 3.85, 5.40, 0.40,
                               "24 for the first cupcake, 24 for the second",
                               size=15, bold=True, color=CHALK)])

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Read: 24 children, 2 cupcakes each.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.35, 2, "Choose: 24 groups of 2. Multiply - double 24.")
                + pic()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.15, 3, "Work: 2 tens + 2 tens = 4 tens. 4 + 4 = 8 ones.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.95, 4, "Write: 24 + 24 = 48, so 24 x 2 = 48.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.75, 5, "Check by halving: half of 48 is 24. Yes!")
                + V.answer_banner(sl, 7.10, 5.75, 5.65, "48 cupcakes", size=26,
                                  h=0.66)),
        ]

    return G.built(
        prs, "I Do: How Many Cupcakes?", "teacher", draw,
        [
            "SAY:",
            "- Watch me plan the cupcakes.",
            "- 24 children, 2 cupcakes each. That is 24 groups of 2 - multiply.",
            "- Times 2 is the same as doubling. Double 24.",
            "- 2 tens and 2 tens is 4 tens. 4 ones and 4 ones is 8 ones. 48.",
            "- Check: halving undoes doubling. Half of 48 is 24. It matches.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is happening? Equal groups of 2.",
            "- What fact do I know that helps? Doubles.",
            "- Does halving give back what I started with?",
            "",
            "CHECK (mid-model): before click 4 - boards: double 4 ones? Write it...",
            "chin it... show me. Expect 8.",
            "",
            "CLICK 1 - read.",
            "CLICK 2 - choose: double 24, with the picture.",
            "CLICK 3 - tens, then ones.",
            "CLICK 4 - write it.",
            "CLICK 5 - check by halving, and the answer.",
            "",
            "TEACHER NOTES:",
            "VC2M2A03: doubling and halving for the 2s facts. Point back to the Our",
            "Week questions as you go.",
        ])


# ======================================================================================
# Hinge 1 + re-teach - how many tables?
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        made = []
        for g in G.groups(sl, 1.00, 3.30, 6, 4, d=0.95, dot=0.16, gap=0.16,
                          colour=BLUE):
            made += g
        made.append(textbox(sl, 7.90, 3.35, 4.70, 1.10,
                            ["Groups of 4 until all 24", "children sit: 6 tables."],
                            size=20, bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "How many tables?",
        "24 children sit at tables of 4. How many tables do we need?",
        ["20", "28", "6", "96"], reveal,
        ("C: 24 ÷ 4 = 6 tables. Check: 6 x 4 = 24.", 4.60),
        "Taking away the 4",
        "A takes 4 away from 24. But no children leave - all 24 sit in equal groups "
        "of 4. Equal groups with the total known means divide.",
        2, "I know it is 6 because ...", "C", "As")


def reteach_1(prs):
    def draw(sl):
        for g in G.groups(sl, 1.40, 2.60, 6, 4, d=1.30, dot=0.21, gap=0.45,
                          colour=BLUE):
            pass
        textbox(sl, 1.30, 4.20, 10.60, 0.60, "Count the tables: 4, 8, 12, 16, 20, 24. "
                "6 tables.", size=22, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.30, 11.45, "24 ÷ 4 = 6 tables.", size=26, h=0.70)

    return G.reteach(
        prs, "Fill the Tables", "Put 4 children at each table until all 24 sit.",
        draw,
        ["Each table takes 4 children. I fill a table, then the next.",
         "Count by 4s until I reach 24. That is 6 tables."],
        ["Hands on: 24 counters and paper tables.",
         "Try next on boards: 12 children, tables of 4. Expect 3 tables."])


# ======================================================================================
# We Do - balloons; party cups with money
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        G.story_card(sl, "There are 6 tables. Each table gets 5 balloons. How many "
                         "balloons?")
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "Equal groups, total missing: multiply.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.50, 2, "Count by 5s: 5, 10, 15, 20, 25, 30.")
                + [s for row in G.array(sl, 7.30, 2.70, 6, 5, dot=0.26, gap=0.12,
                                        colour=RED) for s in row]),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.40, 3, "Write: 6 x 5 = 30.")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.60, 12.15,
                                                "30 balloons. Check: 30 ÷ 5 = 6.",
                                                size=24, h=0.62)),
        ]

    return G.built(
        prs, "We Do: Balloons", "whiteboard", draw,
        [
            "SAY:",
            "- I will do step 1: equal groups and the total is missing. Multiply.",
            "- Your turn: draw it and count by 5s on your board. Write it... chin",
            "  it... show me.",
            "",
            "DO:",
            "- Teacher does step 1; students do the rest.",
            "- After step 2, cold call: Why count by 5s? Then: Do you agree? Add",
            "  one thing.",
            "",
            "STEM for the cold call: I know it is 30 because ...",
            "",
            "CLICK 1 - choose: multiply (teacher).",
            "CLICK 2 - the array and count by 5s.",
            "CLICK 3 - 6 x 5 = 30.",
            "CLICK 4 - the answer and the check.",
        ])


def we_do_2(prs):
    def draw(sl):
        G.story_card(sl, "Party cups cost $5 a pack. We have $20. How many packs "
                         "can we buy?")

        def coins():
            made = []
            for i in range(4):  # $5 is a note in Australia, not a coin
                made += [G.W._rect(sl, 7.20 + i * 1.40, 2.95, 1.25, 0.66, G.PURPLE,
                                   line=None, kind=G.MSO_SHAPE.ROUNDED_RECTANGLE),
                         G.W._label(sl, 7.20 + i * 1.40, 2.95, 1.25, 0.66, "$5", 24,
                                    color=G.WHITE)]
            return made

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "$20 shared into $5 packs: divide.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.50, 2, "Count by 5s to 20: 5, 10, 15, 20. 4 jumps.")
                + coins()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.40, 3, "Write: 20 ÷ 5 = 4.")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.60, 12.15,
                                                "4 packs of cups. Check: 4 x 5 = 20.",
                                                size=24, h=0.62)),
        ]

    return G.built(
        prs, "We Do: Party Cups", "whiteboard", draw,
        [
            "SAY:",
            "- Money! Each pack is $5. How many packs for $20?",
            "- Do every step on your board. Write it... chin it... show me.",
            "",
            "DO:",
            "- Students do every step; reveal each after the boards are scanned.",
            "- Hands on: four $5 play notes per table.",
            "- After step 2, cold call: How many $5 make $20? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I know it is 4 packs because ...",
            "",
            "CLICK 1 - divide.",
            "CLICK 2 - count by 5s: 4 jumps.",
            "CLICK 3 - 20 divided by 5 = 4.",
            "CLICK 4 - the answer and the check.",
            "",
            "TEACHER NOTES:",
            "VC2M2N06 names money transactions. Fully faded.",
        ])


# ======================================================================================
# Hinge 2 + re-teach - does it make sense?
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        a = G.tens_ones(sl, 1.30, 3.35, 2, 4, unit=0.32)
        b = G.tens_ones(sl, 3.80, 3.35, 2, 4, unit=0.32)
        return (a["tens"] + a["ones"] + b["tens"] + b["ones"]
                + [textbox(sl, 6.60, 3.35, 6.00, 1.10,
                           ["2 cupcakes each is MORE than 24.", "Double 24 = 48."],
                           size=20, bold=True, color=CHALK)])

    return G.hinge(
        prs, "Does it make sense?",
        "Sam says 24 children need 12 cupcakes if each gets 2. What is right?",
        ["12", "26", "48", "22"], reveal,
        ("C: 2 each is double 24 = 48 cupcakes.", 4.65),
        "Halving instead of doubling",
        "A halves 24. But every child gets 2, so we need MORE cupcakes than "
        "children, not fewer. Two each means double.",
        3, "I know it is 48 because ...", "C", "As",
        teacher=["Decision point 2: does the answer make sense in the story?"])


def reteach_2(prs):
    def draw(sl):
        for i in range(4):
            G.op_chip(sl, 1.60 + i * 2.60, 2.55, "child", 1.05, fill=BLUE, size=14)
            for j in range(2):
                G.op_chip(sl, 1.45 + i * 2.60 + j * 0.70, 3.75, "", 0.55, fill=ORANGE)
        textbox(sl, 1.30, 4.45, 10.60, 0.60,
                "4 children, 2 cupcakes each: 8 cupcakes. More cupcakes than "
                "children!", size=21, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "Two each means double.", size=26,
                        h=0.70)

    return G.reteach(
        prs, "Two Each Means Double", "Act it out with 4 children first.", draw,
        ["4 children each get 2 cupcakes. Hand them out: 2, 4, 6, 8.",
         "There are more cupcakes than children. That is why we double."],
        ["Hands on: 4 students and 8 counters as cupcakes.",
         "Try next on boards: 10 children, 2 each. Expect 20."])


# ======================================================================================
# Summarise - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    G.array(sl, x + 0.50, y + 0.05, 2, 6, dot=0.28, gap=0.14, colour=BLUE)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "4 tables of 5 children. How many?", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Equal groups: 4 x 5 = 20.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Check: 20 ÷ 5 = 4. 20 children.", size=15,
            bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn: finish planning the party in your scrapbook.",
    "- Start with the green Enabler. Every answer gets a check.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in Hinge 1.",
    "- Hands on: counters and play money on every table.",
    "- Enabling Scaffold: arrays and money drawn.",
    "- Feedback names the step: You checked by halving - that is how you knew",
    "  48 made sense.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 12  (b) 5  (c) 5.",
    "Core: (d) 3 x 4 = 12 slices  (e) 20 - 6 = 14  (f) 10 divided by 2 = 5 hats.",
    "Extension: (g) 60 cupcakes, 6 boxes  (h) open - e.g. 10 hats; 5 hats and 2",
    "horns; 4 horns.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (f) answered 8: took 2 away from 10 instead of sharing $10 into $2 lots.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Plan the Party",
        "First, ask what is happening.   Next, choose and work it out.   "
        "Then, check it makes sense.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.72, q_size=16,
                     a_size=15, questions=[
                         ("2 rows of 6 chairs. How many chairs?", "12"),
                         ("10 cups on 2 tables, the same on each. How many on a "
                          "table?", "5"),
                         ("8 balloons. 3 pop. How many left?", "5"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[
                      ("3 pizzas, 4 slices each. How many slices?", "12 slices"),
                      ("20 - 6 = ?", "14"),
                      ("Party hats cost $2. How many for $10?", "5 hats"),
                  ]),
        extension=dict(label="Extension", q_size=14, a_size=13, questions=[
            ("30 children, 2 cupcakes each. Boxes hold 10. How many boxes?",
             "60 cupcakes, 6 boxes"),
            ("Spend exactly $20: hats $2, horns $5. Find 2 ways.",
             "e.g. 10 hats; 5 hats + 2 horns"),
            ("4 tables, 6 plates each. 5 plates break. How many are left?",
             "24, then 19"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    resource_key=3,
    lesson_label="Lesson 3",
    topic="The Party Planner: All Four Operations",
    header_notes=[
        "SAY:",
        "- Today we plan a class party with add, take away, multiply and divide.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 3 of 5. The Party Planner from the Grade 2",
        "planner, taught explicitly: the teacher models one part of the plan,",
        "the class plans two parts together, then students finish it.",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (tables of 4), Hinge 2 (does it make sense?),",
        "Exit Ticket.",
    ],
    review_focus="Time: Reading Clocks",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Telling the time.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of time, then a two-item Do Now from Sessions 1 and 2.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Multiplication",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Multiplication"),
    launch_title="Prior Knowledge: Our Class Party",
    launch_materials="Counters, play money",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- Play money ($5 notes) and counters on every table.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 3)),
    intention="We are learning to use all four operations to plan a party.",
    criteria=["use a picture to solve a party problem.",
              "choose the operation for each part of the plan.",
              "check my answer makes sense."],
    li_notes=G.li_notes("solving with a picture (Level 1, VC2M1N06)",
                        "choosing the operation (VC2M2N06)",
                        "checking it makes sense, by halving or the opposite fact "
                        "(VC2M2A03)"),
    word_a="Array",
    word_b="Double",
    mini_a=mini_array,
    mini_b=mini_double,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_array,
    vocab_b=vocab_double,
    explore_title="The Party Planner",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Plan the Party",
                          "Scrapbooks, counters, play money",
                          ["Ask what is happening.", "Choose and work it out.",
                           "Check it makes sense."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("5 tables with 4 children at each. How many children?",
                    "Mia: 12 cupcakes on 2 plates, the same on each. She wrote "
                    "12 + 2 = 14. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=19,
    exit_notes=G.exit_notes(
        "how many children.", "find Mia's mistake and fix it.",
        "(1) 5 x 4 = 20. (2) Sharing is divide: 12 divided by 2 = 6 on each plate.",
        "Session 4's fluency is division by equal groups - sit with them there.",
        "Session 4's Do Now has the same error - work with them then."),
    reflect_criteria=["I can use a picture to solve a party problem.",
                      "I can choose the operation for each part of the plan.",
                      "I can check my answer makes sense."],
    reflect_question="Turn and talk: how did you check an answer made sense?",
    reflect_notes=G.reflect_notes("Next session: find all the answers on the farm."),
)
