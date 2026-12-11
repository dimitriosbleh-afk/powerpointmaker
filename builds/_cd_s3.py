"""
Session 3 - Show the Data (Year 3/4, Term 4 Week 9).

Core: VC2M3ST02 - create and compare different representations of a data set
and interpret the data in context; VC2M4ST01 - many-to-one pictographs and
column graphs, "read all information about a representation before making
judgements" (the key); VC2M4ST02 - compare displays and their usefulness.

Floor: VC2M2ST02 - one-to-one picture graphs beside a column graph of the same
data. Ceiling: VC2M5ST01 - the mode (including two modes) and choosing a
display.

Hinge 1 checks reading a scale of 2s between gridlines; Hinge 2 checks reading
the key, including a half symbol.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, step_chip, textbox
import _frac_vis as V
import _wp_vis as WP
import _cd_vis as CD
from _cd_vis import option_row, ring
from _cd_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)


# ======================================================================================
# Daily Review - fractions: sharing equally is dividing
# ======================================================================================

def _share(groups, per, d=0.78):
    def draw(sl, x, y, w, h):
        width = groups * d + (groups - 1) * 0.14
        WP.circles(sl, x + w - width, y + 0.10, groups, per, d=d, dot=0.13,
                   gap=0.14, per_row=3 if per > 4 else 2)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Sharing Makes Fractions",
        "Share equally. What fraction does each get? How many is that?",
        [
            {"q": "12 shared by 3", "a": "1/3 each = 4", "draw": _share(3, 4)},
            {"q": "15 shared by 5", "a": "1/5 each = 3", "draw": _share(5, 3, 0.70)},
            {"q": "20 shared by 4", "a": "1/4 each = 5", "draw": _share(4, 5)},
            {"q": "1/3 of 18", "a": "6  (18 shared by 3)", "draw": _share(3, 6)},
        ],
        [
            "SAY:",
            "- Daily Review. Fractions and sharing.",
            "- When we share equally between 3, each person gets one third.",
            "  So one third of 12 is 12 divided by 3.",
            "- Write the fraction and how many. Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "- Point to the circles: count the groups for the fraction, count one",
            "  group for how many.",
            "",
            "CLICK 1 - 1/3 each, 4 each.",
            "CLICK 2 - 1/5 each, 3 each.",
            "CLICK 3 - 1/4 each, 5 each.",
            "CLICK 4 - one third of 18 is 6.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of fractions as division. Keep it brisk - about 4",
            "minutes. Say one third, not one over three.",
            "",
            "WATCH FOR:",
            "- 1/4 for 12 shared by 3: the student counted the dots in a group as",
            "  the denominator. The bottom number is how many groups.",
        ],
        question_size=22,
        answer_size=22,
    )


def _ben_tally(sl, x, y, w, h):
    CD.tally(sl, x + w - 1.60, y + 0.08, 7, h=0.55)


def do_now_1(prs):
    return do_now(
        prs, "Chance and Tallies",
        [
            {"q": "Spinner: 3 red parts, 1 blue. Landing on red is ...?",
             "a": "likely (3 of 4 parts)"},
            {"q": "Ben says this tally is 8. Fix it.",
             "a": "7: one gate of 5, then 2", "draw": _ben_tally},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - likely: 3 of the 4 parts are red.",
            "CLICK 2 - 7. Ben counted the line across as a sixth line.",
            "",
            "TEACHER NOTES:",
            "Item 2 is an error to fix. The line across closes the gate - it is",
            "the fifth mark, not an extra one.",
        ])


# ======================================================================================
# Number Fluency - the bus stop, no remainders
# ======================================================================================

FLUENCY_FOCUS = "Division: The Bus Stop"

FLUENCY_MODEL = dict(
    title="I Do: 852 ÷ 4",
    icon_name="teacher",
    divisor="4",
    digits=["8", "5", "2"],
    quotient=[],
    steps=[
        {"q": (0, "2"),
         "text": "8 hundreds shared by 4 is 2 hundreds. None left over."},
        {"q": (1, "1"), "rn": (2, "1"),
         "text": "5 tens shared by 4 is 1 ten, with 1 ten left over.",
         "flag": "1 ten = 10 ones"},
        {"q": (2, "3"),
         "text": "10 ones and 2 ones is 12 ones. 12 shared by 4 is 3."},
    ],
    answer="852 ÷ 4 = 213",
    check="Check: 213 x 4 = 852.",
    note_lines=[
        "SAY:",
        "- Watch me share 852 between 4 with the bus stop.",
        "- Hundreds first. 8 hundreds shared by 4 is 2 hundreds each.",
        "- Tens. 5 tens shared by 4 is 1 ten each, and 1 ten is left over.",
        "- I cannot share 1 ten between 4, so I rename it: 1 ten becomes 10",
        "  ones. I write a small 1 in front of the 2.",
        "- Ones. 12 ones shared by 4 is 3. The answer is 213.",
        "",
        "THINK ALOUD:",
        "- Is anything left over in this column? Then I rename it into the next",
        "  column.",
        "",
        "CHECK (mid-model): before click 3 - boards: how many ones do we",
        "share now? Write it... chin it... show me. Expect 12.",
        "",
        "CLICK 1 - the hundreds.",
        "CLICK 2 - the tens, and the rename.",
        "CLICK 3 - the ones.",
        "CLICK 4 - the answer and the check.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 534 ÷ 3",
    icon_name="whiteboard",
    divisor="3",
    digits=["5", "3", "4"],
    quotient=[],
    steps=[
        {"q": (0, "1"), "rn": (1, "2"),
         "text": "5 hundreds shared by 3 is 1 hundred, with 2 hundreds left over.",
         "flag": "2 hundreds = 20 tens"},
        {"q": (1, "7"), "rn": (2, "2"),
         "text": "23 tens shared by 3 is 7 tens, with 2 tens left over.",
         "flag": "2 tens = 20 ones"},
        {"q": (2, "8"),
         "text": "24 ones shared by 3 is 8."},
    ],
    answer="534 ÷ 3 = 178",
    check="Check: 178 x 3 = 534.",
    note_lines=[
        "SAY:",
        "- Your turn. 534 shared by 3. Set it out on your whiteboard.",
        "- Two renames in this one.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 2 minutes. Scan every board before you click.",
        "",
        "CLICK 1 - the hundreds, and the first rename.",
        "CLICK 2 - the tens, and the second rename.",
        "CLICK 3 - the ones.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- 111 r 1: the student shared 3 tens instead of 23 tens - they forgot",
        "  to rename the 2 hundreds left over into the tens.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: The Bus Stop",
    worked=dict(
        divisor="4",
        digits=["6", "2", "4"],
        quotient=["1", "5", "6"],
        renames={1: "2", 2: "2"},
        answer="624 ÷ 4 = 156",
        hints=["First, 6 hundreds by 4 is 1, 2 left.",
               "RENAME: 2 hundreds = 20 tens, so 22 tens.",
               "Next, 22 tens by 4 is 5, 2 left. RENAME: 24 ones.",
               "Then, 24 ones by 4 is 6."],
    ),
    hint_size=12,
    questions=[
        ("69 ÷ 3", "23"),
        ("72 ÷ 4", "18"),
        ("396 ÷ 3", "132"),
        ("545 ÷ 5", "109"),
        ("738 ÷ 6", "123"),
        ("87 ÷ 4", "21 r 3"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Copy the set-out on the left. Show every rename.",
        "- Number 6 does not share out evenly. Write what is left as r and the",
        "  number - we practise that tomorrow.",
        "",
        "DO:",
        "- 5 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Q4 has a zero in the answer: 4 tens shared by 5 is 0 tens, rename to",
        "45 ones. Q6 previews remainders.",
    ],
)


# ======================================================================================
# Launch - one data set, three displays
# ======================================================================================

FRUIT = [("apple", 6), ("banana", 4), ("grapes", 7), ("orange", 3)]


def launch(prs):
    def draw(sl):
        for x, head in ((0.55, "Table"), (4.75, "Picture graph"), (8.95, "Column graph")):
            V.panel(sl, x, 2.05, 3.95, 3.85)
            textbox(sl, x + 0.12, 2.10, 3.70, 0.40, head, size=19, bold=True,
                    color=CHALK)

        def table():
            base, _ = CD.grid_table(sl, 0.85, 2.65,
                                    [1.90, 1.40],
                                    [["Fruit", "Votes"]] +
                                    [[f, str(n)] for f, n in FRUIT],
                                    row_h=0.56, size=18, head_fill=CHALK)
            return base

        def pictures():
            made = []
            for i, (f, n) in enumerate(FRUIT):
                y = 2.75 + i * 0.62
                made.append(textbox(sl, 4.85, y, 1.10, 0.40, f, size=16, bold=True,
                                    color=BLACK, anchor=CD.MSO_ANCHOR.MIDDLE))
                for k in range(n):
                    made += CD.symbol(sl, 6.00 + k * 0.36, y + 0.05, 0.30)
            made.append(textbox(sl, 4.85, 5.30, 3.70, 0.40,
                                "1 picture = 1 vote", size=15, bold=True,
                                color=BLUE))
            return made

        def columns():
            g = CD.column_graph(sl, 9.00, 2.55, 3.80, 3.25,
                                [f for f, _ in FRUIT], [n for _, n in FRUIT], 8, 1,
                                y_label="Votes", size=12, cat_size=11)
            return g["frame"] + [s for b in g["bars"] for s in b]

        return [
            capture(sl, table),
            capture(sl, pictures),
            capture(sl, columns),
            capture(sl, lambda: V.rule_banner(
                sl, 0.55, 6.10, 12.35,
                "Same data, three displays. Which shows the most popular fastest?",
                size=20, h=0.64)),
        ]

    return built(
        prs, "Same Data, Three Ways", "turntalk", draw,
        [
            "SAY:",
            "- A class voted for their favourite fruit. Here is the data in a table.",
            "- Here it is again as a picture graph: one picture for each vote.",
            "- And again as a column graph.",
            "- Turn and tell: which display shows the most popular fruit the",
            "  fastest? Which shows the exact numbers best?",
            "",
            "DO:",
            "- After turn and tell, cold call two pairs: I think the ... is easier",
            "  because ...",
            "",
            "CLICK 1 - the table.",
            "CLICK 2 - the picture graph.",
            "CLICK 3 - the column graph.",
            "CLICK 4 - the big question.",
            "",
            "TEACHER NOTES:",
            "Level 2 floor (VC2M2ST02): compare displays of the same data. Most",
            "will say the picture graph or column graph shows grapes is most",
            "popular at a glance; the table gives exact numbers. Both are right.",
        ],
        prompt="Our favourite fruit: the same votes shown three ways.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_graph(sl, cx, top, cw, ch):
    g = CD.column_graph(sl, cx - 1.45, top + 0.20, 2.90, 1.70, ["A", "B", "C"],
                        [3, 5, 2], 6, 2, y_label=None, size=11)
    del g
    textbox(sl, cx - 2.10, top + 1.95, 4.20, 0.40, "columns show how many",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_key(sl, cx, top, cw, ch):
    CD.symbol(sl, cx - 1.20, top + 0.55, 0.70)
    textbox(sl, cx - 0.40, top + 0.55, 2.00, 0.70, "= 2", size=34, bold=True,
            color=BLUE, anchor=CD.MSO_ANCHOR.MIDDLE)
    textbox(sl, cx - 2.10, top + 1.60, 4.20, 0.40, "one picture is worth 2",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Column graph. Columns that show how many are in each group.",
    "- Key. It tells us what one picture is worth.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Both are named in VC2M4ST01 (many-to-one pictographs, column graphs).",
    "The key is the read all information first idea from its elaborations.",
]


def vocab_graph(prs):
    def example(sl, x, y, w, h):
        CD.column_graph(sl, x + 1.90, y - 0.10, 3.30, 2.85, ["walk", "car", "bus"],
                        [8, 12, 5], 12, 2, title="How we get to school",
                        y_label="Students", size=12)

    def nonexample(sl, x, y, w, h):
        CD._line(sl, x + 1.20, y + 0.10, x + 1.20, y + 2.30, width=2.0)
        CD._line(sl, x + 1.20, y + 2.30, x + 4.60, y + 2.30, width=2.0)
        for i, v in enumerate((8, 12, 5)):
            bh = 2.0 * v / 12.0
            CD._rect(sl, x + 1.50 + i * 1.05, y + 2.30 - bh, 0.70, bh,
                     CD.BAR_FILLS[i], line=BLACK, line_w=1.0)
        textbox(sl, x + 1.20, y + 2.38, 3.40, 0.40, "? ? ?", size=18, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Column Graph",
        "A column graph uses columns to show how many are in each group.",
        ["Title, labels and a scale.", "Car: 12 students."],
        ["No title, no labels, no scale.", "We cannot tell how many."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Column graph. Say it with me.",
            "- This one has a title, so we know what it is about. Labels under",
            "  each column. A scale up the side, counting by 2s.",
            "- The car column reaches 12. 12 students come by car.",
            "- Non-example: the same columns, but no title, labels or scale. We",
            "  cannot tell what it shows or how many.",
            "",
            "DO:",
            "- Ask: how many walk? Boards. Write it... chin it... show me.",
            "  Expect 8.",
            "",
            "WATCH FOR:",
            "- Students who count gridlines instead of reading the scale numbers.",
        ])


def vocab_key(prs):
    def example(sl, x, y, w, h):
        for i in range(3):
            CD.symbol(sl, x + 0.60 + i * 0.85, y + 0.35, 0.70)
        CD.symbol(sl, x + 0.60, y + 1.40, 0.45)
        textbox(sl, x + 1.15, y + 1.38, 3.50, 0.50, "= 2 students", size=20,
                bold=True, color=BLUE, anchor=CD.MSO_ANCHOR.MIDDLE)
        textbox(sl, x + 0.30, y + 2.05, 4.80, 0.55, "3 pictures = 6 students",
                size=22, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        for i in range(3):
            CD.symbol(sl, x + 0.60 + i * 0.85, y + 0.35, 0.70)
        CD.symbol(sl, x + 0.60, y + 1.40, 0.45)
        textbox(sl, x + 1.15, y + 1.38, 3.50, 0.50, "= 2 students", size=20,
                bold=True, color=BLUE, anchor=CD.MSO_ANCHOR.MIDDLE)
        textbox(sl, x + 0.30, y + 2.05, 4.80, 0.55, "3 pictures = 3 students",
                size=22, bold=True, color=RED)

    return vocab_card(
        prs, "Key",
        "The key tells you what one picture is worth. Read it first.",
        ["Each picture is 2 students.", "Count by 2s: 2, 4, 6."],
        ["The key was not read.", "Each picture was counted as 1."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Key. Say it with me.",
            "- The key says one picture is worth 2 students. So 3 pictures is 2,",
            "  4, 6. 6 students.",
            "- Non-example: this student counted the pictures, 3, and did not read",
            "  the key. Always read the key first.",
            "",
            "DO:",
            "- Ask: if the key said 1 picture = 5, how many would 3 pictures be?",
            "  Boards. Write it... chin it... show me. Expect 15.",
            "",
            "WATCH FOR:",
            "- Students who skip the key. This is Hinge 2.",
        ])


# ======================================================================================
# I Do - frequency table to column graph
# ======================================================================================

SCHOOL = [("walk", 8), ("car", 12), ("bus", 5), ("bike", 3)]
G_ARGS = dict(x=4.55, y=1.90, w=8.20, h=4.95)


def i_do_1(prs):
    def draw(sl):
        CD.grid_table(sl, 0.60, 1.95, [1.75, 1.45],
                      [["Travel", "Students"]] + [[k, str(v)] for k, v in SCHOOL],
                      row_h=0.52, size=18, head_fill=CHALK)
        g = {}

        def frame():
            g.update(CD.column_graph(sl, G_ARGS["x"], G_ARGS["y"], G_ARGS["w"],
                                     G_ARGS["h"], [k for k, _ in SCHOOL],
                                     [v for _, v in SCHOOL], 12, 2,
                                     title="How do we get to school?",
                                     y_label="Number of students",
                                     x_label="How we travel", size=16))
            # The bars are revealed one at a time, so pull them off the base.
            return g["frame"]

        texts = ["Title, labels, and a scale of 2s.", "Draw each column to its number.",
                 "Read it: car is most, bike least.",
                 "Compare: 12 - 8 = 4 more by car."]

        def chip(i):
            y = 4.75 + i * 0.52
            return [step_chip(sl, 0.60, y, "Step %d" % (i + 1), w=1.15),
                    textbox(sl, 1.82, y - 0.02, 2.65, 0.56, texts[i], size=14,
                            bold=True, color=BLACK, anchor=CD.MSO_ANCHOR.MIDDLE)]

        made = capture(sl, frame)
        bars = g["bars"]
        bar_ids = set(sh.shape_id for bar in bars for sh in bar)
        steps = [[sh for sh in made if sh.shape_id not in bar_ids]
                 + capture(sl, lambda: chip(0))]
        steps.append(bars[0] + capture(sl, lambda: chip(1)))
        steps.append(bars[1])
        steps.append(bars[2])
        steps.append(bars[3])
        steps.append(capture(sl, lambda: chip(2)))
        steps.append(capture(sl, lambda: chip(3)))
        return steps

    return built(
        prs, "I Do: From Table to Column Graph", "teacher", draw,
        [
            "SAY:",
            "- Here is our table: how students in a Year 3/4 class get to school.",
            "- Every column graph needs a title, labels on both axes and a scale.",
            "- The biggest number is 12, so my scale counts by 2s up to 12.",
            "- Walk is 8: up to the 8 line. Car is 12: right to the top.",
            "- Bus is 5. There is no 5 line - 5 is halfway between 4 and 6.",
            "- Bike is 3, halfway between 2 and 4.",
            "- Now I read it. Car is the tallest, so most students come by car.",
            "  Bike is shortest. 12 take away 8 is 4 more by car than walk.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is my biggest number? That decides my scale.",
            "- Where does an odd number go on a scale of 2s? Halfway.",
            "",
            "CHECK (mid-model): before click 4 - boards: where does 5 go on a",
            "scale of 2s? Write it... chin it... show me. Expect halfway between",
            "4 and 6.",
            "",
            "CLICK 1 - title, labels and scale.",
            "CLICK 2 - walk: 8.",
            "CLICK 3 - car: 12.",
            "CLICK 4 - bus: 5, halfway.",
            "CLICK 5 - bike: 3, halfway.",
            "CLICK 6 - read it.",
            "CLICK 7 - compare.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2 (VC2M3ST02). The 'how do we get to school'",
            "context is from the VC2M2ST01 elaborations. Students could also enter",
            "the table in a spreadsheet and make the chart (VC2M3ST01).",
        ],
        prompt=None,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

PIES = [("Mon", 4), ("Tue", 7), ("Wed", 10)]
H1 = dict(x=1.90, y=1.95, w=4.90, h=3.55)


def hinge_1(prs):
    options = [("A", "7"), ("B", "6"), ("C", "8"), ("D", "3½")]

    def draw(sl):
        CD.column_graph(sl, H1["x"], H1["y"], H1["w"], H1["h"],
                        [k for k, _ in PIES], [v for _, v in PIES], 10, 2,
                        title="Pies sold", y_label="Pies", size=14)
        centres = []
        for i, (letter, value) in enumerate(options):
            x = 7.30 + (i % 2) * 2.65
            y = 2.05 + (i // 2) * 1.10
            CD._rect(sl, x, y, 2.45, 0.92, CD.PALE_BLUE, line=BLUE)
            textbox(sl, x + 0.10, y + 0.05, 0.45, 0.40, letter, size=18, bold=True,
                    color=BLUE)
            textbox(sl, x + 0.36, y, 2.00, 0.92, value, size=30, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=CD.MSO_ANCHOR.MIDDLE)
            centres.append((x + 1.225, y + 0.46))

        gx = H1["x"] + 0.95
        y7 = CD.graph_y(H1["y"], H1["h"], 10, 7)

        def guide():
            made = [ring(sl, centres[0][0], centres[0][1], 2.70, 1.12)]
            line = CD._line(sl, gx, y7, gx + 2.55, y7, color=RED, width=2.5)
            line.line.dash_style = 4
            made.append(line)
            made.append(textbox(sl, H1["x"] - 0.15, y7 - 0.18, 0.55, 0.36, "7",
                                size=16, bold=True, color=RED,
                                align=PP_ALIGN.RIGHT))
            return made

        return [
            capture(sl, guide),
            capture(sl, lambda: V.answer_banner(
                sl, 7.30, 4.40, 5.10, "A: 7 - halfway from 6 to 8", size=20,
                h=0.62)),
        ]

    return hinge(
        prs, "How many pies on Tuesday?",
        "Read the scale. Show me A, B, C or D.",
        draw,
        "Reading the nearest gridline",
        "B and C read the nearest line, 6 or 8. The scale goes up in 2s, so the "
        "top of the column halfway between 6 and 8 is 7.",
        [
            "SAY:",
            "- How many pies were sold on Tuesday? Look at the scale first.",
            "- Write A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs and Cs.",
            "",
            "CLICK 1 - the correct option and the line across to the scale.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose A - move on to the pictograph.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose A: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know it is 7 because the scale ...",
            "",
            "TEACHER NOTES:",
            "D (3 and a half) counts the gridlines instead of reading the scale.",
        ],
    )


COLOURS_VOTE = [("red", 3), ("blue", 5), ("green", 2)]


def reteach_1(prs):
    rt = dict(x=0.80, y=2.05, w=6.60, h=3.55)

    def draw(sl):
        CD.column_graph(sl, rt["x"], rt["y"], rt["w"], rt["h"],
                        [c for c, _ in COLOURS_VOTE], [n for _, n in COLOURS_VOTE],
                        10, 2, title="Favourite colour", y_label=None, size=16,
                        fills=[CD.COLOURS[c] for c, _ in COLOURS_VOTE])
        gx = rt["x"] + 0.95
        slot_w = (rt["w"] - 1.05) / 3.0
        for value, slot in ((3, 0), (5, 1)):
            vy = CD.graph_y(rt["y"], rt["h"], 10, value)
            line = CD._line(sl, gx, vy, gx + (slot + 0.2) * slot_w, vy, color=RED,
                            width=2.0)
            line.line.dash_style = 4
            textbox(sl, rt["x"] - 0.05, vy - 0.18, 0.42, 0.36, str(value), size=16,
                    bold=True, color=RED, align=PP_ALIGN.RIGHT)
        textbox(sl, 7.80, 2.20, 4.80, 3.00,
                ["Count the lines: 2, 4, 6.",
                 "Red stops halfway between 2 and 4. That is 3.",
                 "Blue stops halfway between 4 and 6. That is 5."],
                size=20, bold=True, color=CHALK, space_after=10)
        V.answer_banner(sl, 0.80, 5.85, 11.75,
                        "Halfway between two lines is the number in the middle.",
                        size=22, h=0.66)

    return reteach(
        prs, "Halfway on a Scale of 2s",
        "The scale counts by 2s. Some columns stop between two lines.",
        draw,
        [
            "SAY:",
            "- This scale counts by 2s: 0, 2, 4, 6, 8, 10.",
            "- The red column stops between 2 and 4. Halfway between 2 and 4 is",
            "  3. Red is 3.",
            "- Blue stops halfway between 4 and 6. That is 5.",
            "- Green reaches the 2 line exactly: 2.",
            "",
            "DO:",
            "- Run a finger up from the column top to the scale, then say the two",
            "  numbers it sits between.",
            "- Try next on boards: a column halfway between 6 and 8. Expect 7.",
        ],
    )


# ======================================================================================
# I Do 2 - many-to-one pictograph, then We Do - read a key of 4
# ======================================================================================

def i_do_2(prs):
    def draw(sl):
        p = CD.pictograph(sl, 0.80, 2.05, [k for k, _ in SCHOOL],
                          [v for _, v in SCHOOL], 2, label_w=1.40, d=0.62,
                          gap=0.18, row_h=0.76, size=20,
                          key_text="2 students", reveal_rows=True,
                          title="How do we get to school?")
        steps = [p["key"]]
        for i, (k, v) in enumerate(SCHOOL):
            word = "%d pictures" % (v // 2) if v % 2 == 0 else \
                "%d and a half pictures" % (v // 2)
            steps.append(p["rows"][i] + capture(sl, lambda i=i, k=k, v=v, w=word:
                textbox(sl, 7.50, 2.59 + i * 0.76, 5.20, 0.60,
                        "%s %d = %s" % (k, v, w), size=19, bold=True,
                        color=GREEN if v % 2 == 0 else RED,
                        anchor=CD.MSO_ANCHOR.MIDDLE)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.80, 6.40, 11.90,
            "Read the key first. Count by 2s. Half a picture is 1.", size=20,
            h=0.54)))
        return steps

    return built(
        prs, "I Do: One Picture, Many Students", "teacher", draw,
        [
            "SAY:",
            "- The same school data. This time one picture stands for 2 students.",
            "  I read the key first.",
            "- Walk is 8. 8 is 4 groups of 2, so 4 pictures.",
            "- Car is 12: 6 pictures.",
            "- Bus is 5. 4 pictures would be 8 - too many. 2 pictures is 4, and 1",
            "  more student is half a picture. 2 and a half pictures.",
            "- Bike is 3: 1 picture and a half.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is one picture worth? Read the key before anything else.",
            "- Is the number odd? Then I need half a picture.",
            "",
            "CHECK (mid-model): before click 4 - boards: how do I show 5 when one",
            "picture is 2? Write it... chin it... show me. Expect 2 and a half.",
            "",
            "CLICK 1 - the key.",
            "CLICK 2 - walk: 4 pictures.",
            "CLICK 3 - car: 6 pictures.",
            "CLICK 4 - bus: 2 and a half pictures.",
            "CLICK 5 - bike: 1 and a half pictures.",
            "CLICK 6 - the rule.",
            "",
            "TEACHER NOTES:",
            "Success criterion 3, VC2M4ST01: many-to-one pictographs. This is the",
            "hardest move of the week - go slowly on the half pictures.",
        ],
        prompt=None,
    )


ICE = [("Mon", 12), ("Tue", 6), ("Wed", 20), ("Thu", 10)]


def we_do(prs):
    def draw(sl):
        CD.pictograph(sl, 0.70, 2.00, [k for k, _ in ICE], [v for _, v in ICE], 4,
                      label_w=1.10, d=0.56, gap=0.14, row_h=0.80, size=19,
                      fill=CD.COLOURS["purple"], key_text="4 ice-creams",
                      title="Ice-creams sold")
        qs = [("How many on Monday?", "12  (3 x 4)"),
              ("How many on Wednesday?", "20  (5 x 4)"),
              ("How many on Thursday?", "10  (2 x 4 + 2)"),
              ("How many more Wed than Tue?", "20 - 6 = 14"),
              ("How many in total?", "12 + 6 + 20 + 10 = 48")]
        steps = []
        for i, (q, a) in enumerate(qs):
            y = 2.00 + i * 0.92
            textbox(sl, 6.30, y, 6.50, 0.42, "%d.  %s" % (i + 1, q), size=19,
                    bold=True, color=BLACK)
            steps.append(capture(sl, lambda y=y, a=a: textbox(
                sl, 6.75, y + 0.42, 6.00, 0.42, a, size=19, bold=True,
                color=GREEN)))
        return steps

    return built(
        prs, "We Do: Read the Key", "whiteboard", draw,
        [
            "SAY:",
            "- Key first: one picture is 4 ice-creams. Half a picture is 2.",
            "- I will do Monday. 3 pictures: 4, 8, 12. 12 ice-creams.",
            "- Your turn: Wednesday. Write it... chin it... show me.",
            "- Thursday. Write it... chin it... show me.",
            "- Questions 4 and 5 on your board. Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does question 1; students do 2 to 5 on boards.",
            "- After question 3, cold call: How did you work out the half? Then:",
            "  Do you agree? Add one thing.",
            "",
            "STEM for the cold call: I know half a picture is 2 because ...",
            "",
            "CLICK 1 - Monday: 12 (teacher).",
            "BEFORE CLICK 2 - boards: Wednesday.",
            "CLICK 2 - Wednesday: 20.",
            "BEFORE CLICK 3 - boards: Thursday.",
            "CLICK 3 - Thursday: 10.",
            "BEFORE CLICK 4 - boards: questions 4 and 5.",
            "CLICK 4 - 14 more on Wednesday.",
            "CLICK 5 - 48 in total.",
            "",
            "TEACHER NOTES:",
            "Faded example. Tuesday (1 and a half pictures = 6) is used inside",
            "question 4 - check boards show 6 for Tuesday before the subtraction.",
        ],
        prompt="Key: one picture = 4. Half a picture = 2.",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "3½"), ("B", "35"), ("C", "30"), ("D", "4")]

    def draw(sl):
        p = CD.pictograph(sl, 0.95, 1.95, ["Class 4B"], [35], 10, label_w=1.60,
                          d=0.62, gap=0.18, row_h=0.82, size=20,
                          key_text="10 cans")
        del p
        centres = option_row(sl, options, y=3.70, h=0.90, size=28)
        sx = 0.95 + 1.60 + 0.20

        def counts():
            made = [ring(sl, centres[1][0], centres[1][1], 3.00, 1.12)]
            for i, label in enumerate(("10", "20", "30", "35")):
                made.append(textbox(sl, sx + i * 0.80 - 0.10, 1.40, 0.82, 0.40,
                                    label, size=17, bold=True, color=RED,
                                    align=PP_ALIGN.CENTER))
            return made

        return [
            capture(sl, counts),
            capture(sl, lambda: V.answer_banner(
                sl, 0.95, 4.80, 11.45,
                "B: 35. Three pictures are 30, half a picture is 5.", size=21,
                h=0.56)),
        ]

    return hinge(
        prs, "How many cans did Class 4B collect?",
        None,
        draw,
        "Counting pictures, not reading the key",
        "A and D count the pictures and forget the key. C reads the key but drops "
        "the half. Each whole picture is 10 and half a picture is 5.",
        [
            "SAY:",
            "- Class 4B collected cans. Read the key first.",
            "- How many cans? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and Ds.",
            "",
            "CLICK 1 - the correct option and the count by 10s.",
            "CLICK 2 - the answer and why.",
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
            "The VC2M4ST02 elaboration warns that part-whole symbols are hard to",
            "read. C is that exact trap.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        CD.pictograph(sl, 0.95, 2.60, ["Soccer"], [9], 2, label_w=1.50, d=0.80,
                      gap=0.25, row_h=1.05, size=22, key_text="2 players")
        sx = 0.95 + 1.50 + 0.20
        for i, label in enumerate(("2", "4", "6", "8", "9")):
            textbox(sl, sx + i * 1.05 - 0.10, 2.12, 1.00, 0.45, label, size=24,
                    bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, 8.70, 2.60, 3.90, 1.50,
                ["Count by 2s.", "Half a picture is 1."], size=24, bold=True,
                color=CHALK)
        V.answer_banner(sl, 0.95, 5.35, 11.45, "4 and a half pictures = 9 players",
                        size=26, h=0.70)

    return reteach(
        prs, "Count by the Key",
        "Key: one picture = 2. Count under each picture.",
        draw,
        [
            "SAY:",
            "- The key says one picture is 2 players.",
            "- Count by 2s under each picture: 2, 4, 6, 8.",
            "- Half a picture is half of 2, which is 1. 8 and 1 more is 9.",
            "",
            "DO:",
            "- Give students counters: a pair of counters for each whole picture,",
            "  one counter for the half.",
            "- Try next on boards: 3 and a half pictures, key 2. Expect 7.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

DOT = "●"


def _ex_picture(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Apples  %s" % (DOT * 4), size=16, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.30, "1 %s = 1 apple" % DOT, size=13, bold=True,
            color=BLUE)
    textbox(sl, x, y + 0.66, w, 0.30, "4 apples", size=15, bold=True, color=GREEN)


def _ex_column(sl, x, y, w, h):
    g = CD.column_graph(sl, x + 0.20, y - 0.04, 2.20, 1.04, ["A", "B"], [6, 4],
                        6, 2, y_label=None, size=8)
    del g
    textbox(sl, x + 2.45, y + 0.05, w - 2.45, 0.95,
            ["Title,", "labels,", "scale."], size=12, bold=True, color=GREEN)


def _ex_key(sl, x, y, w, h):
    for i in range(3):
        CD.symbol(sl, x + 0.05 + i * 0.36, y + 0.05, 0.30)
    CD.symbol(sl, x + 0.05 + 3 * 0.36, y + 0.05, 0.30, half=True)
    textbox(sl, x + 1.60, y + 0.02, w - 1.60, 0.34, "%s = 2" % DOT, size=14,
            bold=True, color=BLUE)
    textbox(sl, x, y + 0.48, w, 0.30, "2, 4, 6, then half = 1", size=13,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.74, w, 0.30, "7", size=15, bold=True, color=GREEN)


PART = {"ex_h": 1.40, "q_size": 13, "a_size": 13, "a_dy": 0.44, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, find the row.", "Next, count the pictures.",
                "Then, write how many."],
         worked=_ex_picture,
         questions=[("Dogs %s  Cats %s  Fish %s. Dogs?" % (DOT * 5, DOT * 3, DOT * 2),
                     "5 dogs"),
                    ("How many more dogs than cats?", "2 more"),
                    ("How many pets in all?", "10 pets")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, rule up a title and labels.", "Next, choose a scale.",
                "Then, draw each column."],
         worked=_ex_column,
         questions=[("Draw it: red 6, blue 9, green 4, yellow 7.",
                     "4 columns, scale 0 to 10"),
                    ("Which colour is most popular? Least?",
                     "blue most, green least"),
                    ("How many more chose blue than red?", "9 - 6 = 3 more")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, read the key.", "Next, count by the key.",
                "Then, add half a picture."],
         worked=_ex_key,
         questions=[("Key %s = 2. Soccer: 4 pictures?" % DOT, "8 players"),
                    ("Key %s = 2. Netball: 2 and a half?" % DOT, "5 players"),
                    ("Key %s = 5. Footy: 6 pictures?" % DOT, "30 players")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Show and Read Data", YOU_DO_PARTS,
        top_line="Grid book. Rule up your column graph in Part 2. Start with Part 1.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Part 2: use the grid lines for your scale. Title and labels first.",
            "- Part 3: read the key before you count.",
            "",
            "DO:",
            "- 10 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A or D in Hinge 2.",
            "- Print the Enabling Scaffold for anyone who needs the axes and",
            "  pictures drawn.",
            "- Feedback names the step: You read the key first - that is why your",
            "  count went up in 2s.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 5 dogs  (b) 2 more  (c) 10 pets.",
            "Part 2: (d) 4 columns, scale 0 to 10 (by 1s or 2s), title and",
            "labels  (e) blue most, green least  (f) 3 more.",
            "Part 3: (g) 8  (h) 5  (i) 30.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (d) scales that jump unevenly (0, 2, 5, 10). Ask: does each line go",
            "  up by the same amount?",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.34, "Goals scored: 3, 5, 5, 6, 5, 7", size=15,
            bold=True, color=BLACK)
    CD.grid_table(sl, x + 0.10, y + 0.40, [1.20, 0.65, 0.65, 0.65, 0.65],
                  [["Goals", "3", "5", "6", "7"], ["Times", "1", "3", "1", "1"]],
                  row_h=0.36, size=14, head_fill=CHALK, colours={(1, 2): GREEN})
    textbox(sl, x, y + 1.20, w, 0.36, "Mode = 5 (it is the most common)", size=15,
            bold=True, color=GREEN)
    textbox(sl, x, y + 1.70, w, 1.00,
            ["Two values tie for most?", "Then there are two modes."],
            size=15, bold=True, color=RED)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, make a frequency table.",
         "Next, find the highest frequency: the mode.",
         "Then, choose a display and say why."],
        _ex_extension,
        [
            ("Pets: dog 6, cat 9, fish 4, bird 9. What is the mode? Is there more "
             "than one?",
             "cat and bird: two modes (9 each)"),
            ("Film ratings out of 5: 4, 5, 3, 4, 4, 5, 2, 4, 5. Make a table. "
             "What is the mode?",
             "4 (it came up 4 times)"),
            ("Would you show the ratings as a column graph or a pictograph with "
             "key 2? Explain.",
             "e.g. column graph - either, with a reason"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- The mode is the value with the highest frequency - the most common.",
            "- Sometimes two values tie. Then there are two modes.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) two modes, cat and bird. (k) table 2:1, 3:1,",
            "4:4, 5:3 - mode 4, not the biggest rating. Ratings out of 5 are ordinal",
            "categories even",
            "though they are numbers. (l) open - accept either display with a",
            "reason; the key of 2 would need half pictures for 1 and 3. Level 5",
            "descriptor VC2M5ST01 (mode, choosing a display).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who give the biggest number (5) for the wrong",
            "  reason. Ask: how many times did each rating come up?",
        ],
        blurb="Level 5: the mode",
        worked_heading="Worked example - find the mode",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Data: Show the Data",
    header_notes=[
        "SAY:",
        "- We have run experiments and filled in tables.",
        "- Today we show data in column graphs and pictographs, and read them.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 3 of 4. The many-to-one pictograph is the",
        "hardest move of the week. Session 4 uses both displays in an",
        "investigation.",
        "",
        "TIMING (about 58 of 60 min): Review + Do Now 5, Fluency 8, Launch + Our",
        "Week 6, LI/SC + vocab 5, I Do 6, Hinge 3, I Do + We Do 9, Hinge 3, Your",
        "Turn 10, Exit + Reflect 3. Short of time: skip the Do Now and keep Your",
        "Turn to Parts 1 and 3.",
        "",
        "DECISION POINTS: Hinge 1 (reading a scale), Hinge 2 (reading a key),",
        "Exit Ticket.",
    ],
    review_focus="Fractions: Sharing Equally",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Fractions and sharing.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of fractions as division, then a two-item Do Now.",
    ],
    reviews=[daily_review, do_now_1],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Same Data, Three Ways",
    launch_materials="Whiteboards and markers",
    launch_notes=[
        "SAY:",
        "- For the Launch, whiteboards out. We compare three displays.",
        "",
        "DO:",
        "- Optional: take a quick class vote on favourite fruit first and use",
        "  your own numbers in the turn and tell.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 3)),
    intention="We are learning to show data in column graphs and pictographs and "
              "say what the data tells us.",
    criteria=["read a picture graph where one picture stands for one.",
              "draw a column graph from a table and say what it shows.",
              "read a pictograph key where one picture stands for more than one."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: news, sport and science all show data in graphs.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2ST02), in reach for everyone. The",
        "second is VC2M3ST02. The third is VC2M4ST01.",
    ],
    word_a="Column graph",
    word_b="Key",
    mini_a=mini_graph,
    mini_b=mini_key,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_graph,
    vocab_b=vocab_key,
    explore_title="Show the Data",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) for students who need the",
        "  axes and pictures drawn. The Extension is optional paper for early",
        "  finishers. Click the links to open them.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Key: 1 picture = 4. A row shows 2 and a half pictures. How "
                    "many?",
                    "Key: 1 picture = 5. Ali says 4 pictures means 4 votes. Find the "
                    "mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Read the key first in both questions.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: (1) 4 + 4 + 2 = 10. (2) Ali did not use the key. 4 pictures",
        "is 5, 10, 15, 20 - 20 votes.",
        "",
        "SORT THE BOARDS:",
        "- Question 1 wrong (the half): Session 4 Hinge 2 returns to half",
        "  pictures - sit with these students then.",
        "- Question 2 wrong: revisit with the Session 4 Do Now.",
    ],
    reflect_criteria=["I can read a picture graph.",
                      "I can draw and read a column graph.",
                      "I can read a pictograph key."],
    reflect_question="Turn and talk: what do you look at first on any graph? Why?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: what do you look at first on any",
        "  graph? Why?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: the title, the scale and the key - read everything",
        "before judging. Tomorrow we run our own investigation.",
    ],
)
