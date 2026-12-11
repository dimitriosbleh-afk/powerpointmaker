"""
DCE MODEL EXAMPLE - Grade 1 (Discovery 1) Session 3: Multiplication, equal
groups.

Core: VC2M1N06 (equal grouping with diagrams and materials), VC2M1A01 (skip
counting by 2s, 5s and 10s). Floor: VC2MFN06. Ceiling: VC2M2N05.

Critical feature: check every group is the same, then say ONE skip count for
each group - count by the size of a group, not by the number of groups.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _dce1 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

DOTS = G.dots_row

# ======================================================================================
# Daily Review - tally graphs (one graph, three questions)
# ======================================================================================

FRUIT = [("Apple", 7), ("Banana", 4), ("Grapes", 9), ("Orange", 6)]


def daily_review(prs):
    qs = [("Which fruit is the most popular? How many chose it?",
           "Grapes. 9 children."),
          ("How many more chose apple than banana?", "3 more. 7 - 4 = 3"),
          ("How many children voted altogether?", "26. 7 + 4 + 9 + 6 = 26")]

    def draw(sl):
        G.tally_table(sl, 0.70, 2.20, 4.80, FRUIT, size=20, row_h=0.62)
        textbox(sl, 0.70, 5.45, 4.80, 0.50, "Favourite fruit", size=20, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        steps = []
        for i, (q, a) in enumerate(qs):
            y = 2.15 + i * 1.50
            V.panel(sl, 5.90, y, 6.85, 1.36)
            textbox(sl, 6.05, y + 0.08, 6.55, 0.70, "%d.  %s" % (i + 1, q), size=20,
                    bold=True, color=BLACK)
            steps.append(capture(sl, lambda y=y, a=a: [textbox(
                sl, 6.05, y + 0.82, 6.55, 0.46, a, size=22, bold=True,
                color=GREEN)]))
        return steps

    return G.built(
        prs, "Daily Review: Tally Graph", "whiteboard", draw,
        G.answer_line("1 grapes, 9 | 2 3 more | 3 26 children") + [
            "SAY:",
            "- Daily Review. Read the tally graph. Count each gate of five as 5.",
            "- Write it... Chin it... Show me, after each question.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "",
            "CLICK 1 - grapes, 9.",
            "CLICK 2 - 7 - 4 = 3 more.",
            "CLICK 3 - 7 + 4 + 9 + 6 = 26.",
            "",
            "TRAP: counting a gate as 4 (only the upright marks). Fix: touch the",
            "four lines and the gate, say 5.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval (VC2M1ST01), pitched so every student can attempt",
            "question 1. Question 3 is the stretch.",
        ],
        prompt="Favourite fruit. Answer on your whiteboard.")


def do_now(prs):
    return G.do_now(
        prs, "Count Back",
        [
            {"q": "19 - 6 = ?", "a": "13"},
            {"q": "Max did 16 - 3. He counted 16, 15, 14. Fix it.",
             "a": "15, 14, 13. 16 - 3 = 13"},
        ],
        [
            "SAY:",
            "- Do Now, from earlier this week. Write it... Chin it... Show me.",
            "",
            "CLICK 1 - start at 19, count back 6: 13.",
            "CLICK 2 - Max counted the 16 again. First count back is 15: 13.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 2's exit ticket error with new numbers. Sit with the",
            "students who got Session 2 Question 2 wrong first in the We Do.",
        ])


# ======================================================================================
# Number Fluency - multiplication (Y1-T4W9-S3): arrays and groups
# ======================================================================================

FLUENCY_FOCUS = "Multiplication"

FLUENCY_MODEL = dict(
    title="I Do: 3 rows of 5",
    base=G.margins("Multiplication"),
    steps=[
        ("Draw", "Draw 3 rows of 5 dots. Same number in every row.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 5) + DOTS(3, 1, 5) + DOTS(4, 1, 5)),
        ("Count", "Skip count by the row: 5, 10, 15.",
         [("t", 2, 7, "5", {"color": RED}), ("t", 3, 7, "10", {"span": 2, "color": RED}),
          ("t", 4, 7, "15", {"span": 2, "color": RED})]),
        ("Write", "Write it: 3 x 5 = 15. Box the answer.",
         cells(6, 1, "3x5=15") + [("box", 6, 5, 6)]),
    ],
    notes=[
        "SAY:",
        "- Watch me draw 3 rows of 5. Every row has 5.",
        "- I skip count by the row: 5, 10, 15.",
        "- 3 rows of 5 is 15. I write 3 x 5 = 15. The x says rows of.",
        "",
        "DO:",
        "- Point to each row as you skip count.",
        "",
        "CLICK 1 - draw 3 rows of 5.",
        "CLICK 2 - skip count 5, 10, 15.",
        "CLICK 3 - write 3 x 5 = 15 and box it.",
        "",
        "TEACHER NOTES:",
        "Row Y1-T4W9-S3. The x sign is a Year 2 bridge: say 'rows of' every time.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 2 rows of 10",
    base=G.margins("Multiplication"),
    steps=[
        ("Draw", "Draw 2 rows of 10 dots.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 10) + DOTS(3, 1, 10)),
        ("Count", "Skip count by the row: 10, 20.",
         [("t", 2, 12, "10", {"span": 2, "color": RED}),
          ("t", 3, 12, "20", {"span": 2, "color": RED})]),
        ("Write", "2 x 10 = 20.", cells(6, 1, "2x10=20") + [("box", 6, 6, 7)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. 2 rows of 10. Draw it on your whiteboard.",
        "- Skip count by the row. Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 60 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - 2 rows of 10.",
        "CLICK 2 - 10, 20.",
        "CLICK 3 - 2 x 10 = 20.",
        "",
        "WATCH FOR:",
        "- 12: added 2 and 10. Point to the rows: 2 rows OF 10.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Rows Of",
    worked_steps=[
        ("", "", DOTS(0, 1, 2) + DOTS(1, 1, 2) + DOTS(2, 1, 2) + DOTS(3, 1, 2)),
        ("", "", [("t", r, 4, str(2 * (r + 1)), {"span": 2, "color": RED})
                  for r in range(4)]),
        ("", "", cells(5, 1, "4x2=8") + [("box", 5, 5, 5)]),
    ],
    caption="4 rows of 2 = 8",
    hints=["Skip count by 2s: 2, 4, 6, 8.", "Write 4 x 2 = 8.",
           "Green Q1-2, yellow Q3-4, red Q5-6."],
    questions=[("2 rows of 2", "4"), ("2 rows of 3", "6"), ("5 x 5", "25"),
               ("6 x 2", "12"), ("4 x 3", "12"), ("3 x 6", "18")],
    note_lines=[
        "SAY:",
        "- On whiteboards, one at a time. Six questions. Pick your colour: green 1 and 2, yellow",
        "  3 and 4, red 5 and 6. Draw the rows first.",
        "",
        "DO:",
        "- 4 minutes. Reveal the answers one at a time. Tick or fix.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Mild rows of 2 and 3; Core 5 x 5, 6 x 2; Spicy 4 x 3, 3 x 6 (row",
        "Y1-T4W9-S3). Spicy skip counts by 3s and 6s: drawing is the way in.",
    ],
)


# ======================================================================================
# Launch - pairs of socks
# ======================================================================================

def launch(prs):
    def draw(sl):
        G.story_card(sl, "There are 6 pairs of socks. How many socks altogether?")
        made = G.groups(sl, 1.00, 2.80, 6, 2, d=1.15, dot=0.30, gap=0.30,
                        colour=BLUE)
        del made
        return [
            capture(sl, lambda: [textbox(sl, 1.00 + i * 1.45, 4.05, 1.15, 0.50,
                                         str(2 * (i + 1)), size=26, bold=True,
                                         color=RED, align=PP_ALIGN.CENTER)
                                 for i in range(6)]),
            capture(sl, lambda: V.answer_banner(sl, 1.60, 4.90, 9.80,
                                                "6 groups of 2 = 12 socks", size=28,
                                                h=0.70)),
        ]

    return G.built(
        prs, "Pairs of Socks", "whiteboard", draw,
        G.answer_line("12 socks") + [
            "SAY:",
            "- A pair of socks is 2 socks. There are 6 pairs.",
            "- How many socks altogether? 10 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- SCAN boards. 80%+ -> cold call: did you count by ones or by twos?",
            "  Less -> count each pair with the class, then skip count, re-ask.",
            "",
            "CLICK 1 - skip count by 2s: 2, 4, 6, 8, 10, 12.",
            "CLICK 2 - 6 groups of 2 = 12.",
            "",
            "TRAP: writing 6 or 8 (6 pairs and 2 socks). Fix: touch each sock,",
            "then skip count.",
            "",
            "TEACHER NOTES:",
            "Groups of 2 in a real context, so skip counting has a reason. SC1.",
        ],
        prompt="Is it joining, taking away, equal groups or sharing?")


# ======================================================================================
# Vocabulary - equal groups, skip count
# ======================================================================================

def mini_groups(sl, cx, top, cw, ch):
    G.groups(sl, cx - 1.55, top + 0.55, 3, 3, d=0.90, dot=0.15, gap=0.20)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "the same in every group",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_skip(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.00, top + 0.60, 4.00, 0.80, "5, 10, 15, 20", size=30,
            bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "count by the same jump",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two new words today. Read them with me.",
    "- Equal groups: groups with the same number in each.",
    "- Skip count: count by the same jump - 2s, 5s or 10s.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Equal groups from VC2M1N06; skip counting from VC2M1A01.",
]


def vocab_groups(prs):
    def example(sl, x, y, w, h):
        G.groups(sl, x + 0.55, y + 0.55, 3, 4, d=1.25, dot=0.20, gap=0.30)

    def nonexample(sl, x, y, w, h):
        G.groups(sl, x + 0.55, y + 0.55, 1, 4, d=1.25, dot=0.20)
        G.groups(sl, x + 2.10, y + 0.55, 1, 2, d=1.25, dot=0.20)
        G.groups(sl, x + 3.65, y + 0.55, 1, 6, d=1.25, dot=0.20)

    return G.vocab(
        prs, "Equal groups",
        "Equal groups have the same number in each group.",
        ["3 groups of 4.", "Every group has 4."],
        ["4, 2 and 6.", "Not the same - not equal groups."],
        example, nonexample,
        ["Equal groups: every group has the same number.",
         "Example: 3 groups of 4. Non-example: 4, 2 and 6 - not the same."],
        "Ask: how could we make the non-example equal? Write it... Chin it... "
        "Show me. Expect: 4 in each.")


def vocab_skip(prs):
    def example(sl, x, y, w, h):
        G.groups(sl, x + 0.30, y + 0.55, 4, 5, d=1.05, dot=0.17, gap=0.20)
        for i in range(4):
            textbox(sl, x + 0.30 + i * 1.25, y + 1.70, 1.05, 0.45, str(5 * (i + 1)),
                    size=22, bold=True, color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        G.groups(sl, x + 0.30, y + 0.55, 4, 5, d=1.05, dot=0.17, gap=0.20)
        for i, n in enumerate(("4", "8", "12", "16")):
            textbox(sl, x + 0.30 + i * 1.25, y + 1.70, 1.05, 0.45, n, size=22,
                    bold=True, color=RED, align=PP_ALIGN.CENTER)

    return G.vocab(
        prs, "Skip count",
        "Skip count: count by the same jump - 2s, 5s or 10s.",
        ["4 groups of 5:", "5, 10, 15, 20."],
        ["4, 8, 12, 16 counts by 4s -", "the number of groups."],
        example, nonexample,
        ["Skip count: count by the same jump.",
         "Example: 4 groups of 5. One count for each group: 5, 10, 15, 20.",
         "Non-example: 4, 8, 12, 16. That counts by the number of groups."],
        "Ask: skip count by 10s to 50 with me. Everyone, together, on three. "
        "Expect: 10, 20, 30, 40, 50.")


# ======================================================================================
# Equal groups built one move per click
# ======================================================================================

def groups_slide(prs, title, icon_name, n, per, texts, answer, note_lines,
                 prompt=None, first_click=True, colour=ORANGE):
    """1 the groups (check they are equal), 2 skip count the first groups,
    3 the rest, 4 the answer. first_click=False shows step 1 from the start."""
    d = min(1.35, (11.6 - (n - 1) * 0.22) / n)
    x0 = 0.60 + (12.2 - (n * d + (n - 1) * 0.22)) / 2.0
    gy = 4.45
    half = (n + 1) // 2

    def labels(i0, i1):
        return [textbox(sl_[0], x0 + i * (d + 0.22), gy - 0.52, d, 0.46,
                        str(per * (i + 1)), size=24, bold=True, color=RED,
                        align=PP_ALIGN.CENTER) for i in range(i0, i1)]

    sl_ = []

    def draw(sl):
        sl_.append(sl)

        def one():
            made = G.step_line(sl, 0.60, 2.08, 1, texts[0], w=10.6)
            for g in G.groups(sl, x0, gy, n, per, d=d, dot=min(0.22, d * 0.17),
                              gap=0.22, colour=colour):
                made += g
            return made

        steps = [
            capture(sl, lambda: G.step_line(sl, 0.60, 2.73, 2, texts[1], w=10.6)
                    + labels(0, half)),
            capture(sl, lambda: G.step_line(sl, 0.60, 3.38, 3, texts[2], w=10.6)
                    + labels(half, n)),
            capture(sl, lambda: V.answer_banner(sl, 3.20, 6.10, 6.90, answer, size=28,
                                                h=0.66)),
        ]
        if first_click:
            return [capture(sl, one)] + steps
        one()
        return steps

    return G.built(prs, title, icon_name, draw, note_lines, prompt=prompt,
                   prompt_size=26)


# ======================================================================================
# I Do - 6 groups of 5, then 4 groups of 10
# ======================================================================================

def i_do_1(prs):
    return groups_slide(
        prs, "I Do: 6 Groups of 5", "teacher", 6, 5,
        ["Check: every group has 5. They are equal.",
         "Skip count by 5, one count for each group: 5, 10, 15.",
         "Keep going: 20, 25, 30."],
        "6 groups of 5 is 30",
        G.answer_line("30") + [
            "SAY:",
            "- First I check: every group has five. They are equal groups.",
            "- Now I skip count by fives, one count for each group.",
            "- Five, ten, fifteen. Twenty, twenty-five, thirty. Six groups of five",
            "  is thirty.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is every group the same?",
            "- How many in ONE group? That is my skip count.",
            "- Did I say one number for each group?",
            "",
            "CHECK (mid-model): before click 2 - boards: what do I skip count by?",
            "Write it... Chin it... Show me. Expect: 5.",
            "",
            "CLICK 1 - 6 groups of 5: check they are equal.",
            "CLICK 2 - 5, 10, 15.",
            "CLICK 3 - 20, 25, 30.",
            "CLICK 4 - 6 groups of 5 is 30.",
            "",
            "TRAP: skip counting by 6s (the number of groups). Fix: point to one",
            "group, how many in it? Child skip counts by that number.",
            "EXTENSION: 6 groups of 5 and 5 groups of 6 - same total?",
            "HELP: counters on paper plates, count each plate then skip count.",
            "",
            "TEACHER NOTES:",
            "Critical feature: check equal, then one skip count per group. SC2, SC3.",
        ],
        prompt="6 groups of 5. How many altogether?")


def i_do_2(prs):
    return groups_slide(
        prs, "I Do: 4 Groups of 10", "teacher", 4, 10,
        ["Check: every group has 10. Equal.",
         "Skip count by 10, one count for each group: 10, 20.",
         "Keep going: 30, 40."],
        "4 groups of 10 is 40",
        G.answer_line("40") + [
            "SAY:",
            "- Four groups. Each group has ten. I skip count by tens.",
            "- Ten, twenty, thirty, forty. Four counts for four groups.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- The count matches the size of each group, not the number of groups.",
            "- Four groups, so I stop after four counts.",
            "",
            "CHECK (mid-model): before click 3 - boards: I have said 10, 20. How many",
            "more counts? Write it... Chin it... Show me. Expect: 2.",
            "",
            "CLICK 1 - 4 groups of 10.",
            "CLICK 2 - 10, 20.",
            "CLICK 3 - 30, 40.",
            "CLICK 4 - 4 groups of 10 is 40.",
            "",
            "TRAP: counting 4, 8, 12, 16. Fix: point to one group, how many? Ten.",
            "EXTENSION: How many groups of 10 make 70?",
            "HELP: ten frames - one full frame for each group.",
            "",
            "TEACHER NOTES:",
            "Second model: bigger groups, fewer of them. SC2, SC3.",
        ],
        prompt="4 groups of 10. How many altogether?", colour=BLUE)


# ======================================================================================
# CFU 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        made = []
        for g in G.groups(sl, 2.60, 3.30, 3, 5, d=1.40, dot=0.22, gap=0.60,
                          colour=ORANGE):
            made += g
        return made

    return G.hinge(
        prs, "Which shows 3 groups of 5?",
        "Point to the picture in your head. Write A, B, C or D.",
        ["5, 4 and 6", "5 and 5", "5, 5 and 5", "5 groups of 3"], reveal,
        ("C: 3 groups, 5 in every group.", 4.85),
        "Nearly equal is not equal",
        "A has 3 groups and 15 counters, but 5, 4 and 6 are not the same. Equal groups "
        "need the same number in every group. D is 5 groups of 3 - the same total, "
        "but not 3 groups of 5.",
        1, "I know it is C because ...", "C", "As",
        teacher=["Decision point 1. Under 80% means the We Do starts by counting",
                 "each group before skip counting."])


def reteach_1(prs):
    def draw(sl):
        for g in G.groups(sl, 2.20, 2.40, 3, 5, d=1.70, dot=0.26, gap=0.60,
                          colour=ORANGE):
            pass
        textbox(sl, 1.30, 4.30, 10.60, 0.60,
                "Count each plate: 5, 5, 5. All the same - equal groups.", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "3 groups of 5: 5, 10, 15", size=28,
                        h=0.70)

    return G.reteach(
        prs, "Count Each Plate",
        "3 paper plates. 5 counters on each.", draw,
        ["I count each plate first. 5, 5, 5. They are the same.",
         "Now I skip count: 5, 10, 15. One count for each plate."],
        ["Hands on: 3 paper plates and 15 counters per pair.",
         "Try next on boards: 2 plates of 10. Expect 20."])


# ======================================================================================
# We Do - 8 groups of 2 (teacher checks), 7 groups of 5 (class leads)
# ======================================================================================

def we_do_1(prs):
    return groups_slide(
        prs, "We Do: 8 Groups of 2", "whiteboard", 8, 2,
        ["I check: every group has 2. Skip count by 2s.",
         "You skip count: 2, 4, 6, 8.", "Keep going: 10, 12, 14, 16."],
        "8 groups of 2 is 16",
        G.answer_line("2, 4, 6, 8, 10, 12, 14, 16. 8 groups of 2 is 16") + [
            "SAY:",
            "- I will do step 1. Every group has 2, so we skip count by 2s.",
            "- You skip count the groups. How many altogether? 12 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Teacher does step 1; students skip count on boards.",
            "- SCAN every board, back row first. 80%+ -> cold call: how many counts",
            "  did you say? Then: do you agree? Add one thing.",
            "  Less -> point to each group as the class counts, re-ask.",
            "",
            "STEM for the cold call: I know it is 16 because ...",
            "",
            "CLICK 1 - 2, 4, 6, 8.",
            "CLICK 2 - 10, 12, 14, 16.",
            "CLICK 3 - 8 groups of 2 is 16.",
            "",
            "TRAP: losing track of the groups. Fix: a finger on each group as you",
            "say each number.",
            "EXTENSION: 9 groups of 2?",
            "HELP: pairs of counters, touch each pair.",
            "",
            "TEACHER NOTES:",
            "Faded example: the teacher does the first step only. SC3.",
        ],
        prompt="8 groups of 2. I check, you count.", first_click=False, colour=BLUE)


def we_do_2(prs):
    return groups_slide(
        prs, "We Do: 7 Groups of 5", "whiteboard", 7, 5,
        ["Check every group has 5.", "Skip count by 5s: 5, 10, 15, 20.",
         "Keep going: 25, 30, 35."],
        "7 groups of 5 is 35",
        G.answer_line("7 groups of 5 is 35") + [
            "SAY:",
            "- Your turn to do every step. Check, then skip count.",
            "- How many altogether? 12 seconds. Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Students lead; reveal each step after the boards are scanned.",
            "- SCAN back row first. 80%+ -> reveal. Less -> point to each group as",
            "  the class counts, re-ask.",
            "",
            "CLICK 1 - 7 groups of 5.",
            "CLICK 2 - 5, 10, 15, 20.",
            "CLICK 3 - 25, 30, 35.",
            "CLICK 4 - 7 groups of 5 is 35.",
            "",
            "TRAP: stopping at 30. Fix: count the groups - 7 counts.",
            "EXTENSION: 5 groups of 10 and 9 groups of 2, the same way.",
            "HELP: one finger up for each group as you count.",
            "",
            "TEACHER NOTES:",
            "Fully faded. SC3.",
        ],
        prompt="7 groups of 5. You do every step.")


# ======================================================================================
# CFU 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        made = []
        for i, g in enumerate(G.groups(sl, 1.00, 3.20, 8, 5, d=1.10, dot=0.17,
                                       gap=0.30, colour=ORANGE)):
            made += g
            made.append(textbox(sl, 1.00 + i * 1.40, 4.35, 1.10, 0.40, str(5 * (i + 1)),
                                size=20, bold=True, color=RED, align=PP_ALIGN.CENTER))
        return made

    return G.hinge(
        prs, "Flowers in vases",
        "8 vases. 5 flowers in each vase. How many flowers?",
        ["13", "35", "45", "40"], reveal,
        ("D: 5, 10, 15, 20, 25, 30, 35, 40. 40 flowers.", 4.95),
        "Adding the two numbers",
        "A adds 8 and 5. But there are 8 GROUPS of 5, so we skip count by 5, eight "
        "times. B stopped at 7 groups; C counted one group too many.",
        3, "I know it is 40 because ...", "D", "As",
        teacher=["Decision point 2: before Your Turn. Under the bar: those boards",
                 "work with the teacher on the floor with plates and counters."])


def reteach_2(prs):
    def draw(sl):
        for i, g in enumerate(G.groups(sl, 1.40, 2.40, 4, 5, d=1.70, dot=0.26,
                                       gap=0.70, colour=ORANGE)):
            textbox(sl, 1.40 + i * 2.40, 4.20, 1.70, 0.50, str(5 * (i + 1)), size=26,
                    bold=True, color=RED, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "4 groups of 5 is 20", size=28,
                        h=0.70)

    return G.reteach(
        prs, "Touch and Count",
        "4 plates of 5. Touch each plate and say the skip count.", draw,
        ["I touch a plate and say 5. Next plate, 10. Then 15, 20.",
         "One plate, one count. Four plates, four counts."],
        ["Hands on: 4 plates, 20 counters per pair.",
         "Try next on boards: 3 groups of 10. Expect 30."])


# ======================================================================================
# You Do (Apply) - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    G.groups(sl, x + 0.30, y + 0.05, 3, 2, d=0.75, dot=0.14, gap=0.25)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "5 groups of 2", size=16, bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "All 2. Skip count: 2, 4, 6, 8, 10.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "5 groups of 2 is 10", size=16, bold=True,
            color=GREEN)


YOU_DO_NOTES = [
    "ANSWER: (a) 6 (b) 8 (c) 15 (d) 14 (e) 20 (f) 18 (g) 24 (h) 10",
    "",
    "SAY:",
    "- Your turn, in your scrapbook. Draw the groups, then skip count.",
    "- Start with the green Enabler.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in CFU 1.",
    "- Hands on: unifix cubes - build a tower for each group.",
    "- Enabling Scaffold: the groups drawn.",
    "- Feedback names the step: You checked each group was the same - that is",
    "  why you could skip count.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 2 groups of 3 = 6  (b) 4 groups of 2 = 8  (c) 3 groups of 5 = 15.",
    "Core: (d) 7 groups of 2 = 14  (e) 4 groups of 5 = 20  (f) 9 cars, 2 in each",
    "= 18 people.",
    "Extension: (g) 12 groups of 2 = 24  (h) 10 groups of 5 (50).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) answered 9: added 4 and 5.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Equal Groups",
        "First, draw the groups.   Next, check they are equal.   Then, skip count.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.80, q_size=18,
                     a_size=17, questions=[("2 groups of 3 = ?", "6"),
                                           ("4 groups of 2 = ?", "8"),
                                           ("3 groups of 5 = ?", "15")]),
        core=dict(label="Core", worked=_worked, ex_h=1.40, q_size=18, a_size=17,
                  questions=[("7 groups of 2 = ?", "14"), ("4 groups of 5 = ?", "20"),
                             ("9 cars. 2 people in each. How many people?",
                              "18 people")]),
        extension=dict(label="Extension", q_size=17, a_size=16, questions=[
            ("12 groups of 2 = ?", "24"),
            ("5 groups of 10 is the same as how many groups of 5?", "10 groups"),
            ("6 groups of 5 = ?", "30")]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Multiplication: Equal Groups",
    header_notes=[
        "SAY:",
        "- We have added and taken away. Today: equal groups.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 3 of 5. Make equal groups and skip count by 2s,",
        "5s and 10s to find how many.",
        "",
        "PRIOR KNOWLEDGE: equal grouping with materials (Foundation). If skip",
        "counting feels new, the re-teach slides count each plate first.",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: CFU 1 (equal or not), CFU 2 (count by the group size),",
        "Exit Ticket.",
    ],
    review_focus="Data: Tally Graphs",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Tally graphs.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier in the term, then a two-item Do Now from",
        "Session 2.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Multiplication"),
    launch_title="Prior Knowledge: Pairs of Socks",
    launch_materials="Counters, paper plates",
    launch_notes=[
        "SAY:",
        "- For the I Do you need your whiteboard. Plates and counters on the table.",
        "",
        "DO:",
        "- 4 paper plates and 20 counters per pair.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 3)),
    intention="We are learning to make equal groups and skip count to find how many.",
    criteria=["make groups with the same number in each.",
              "say how many groups and how many in each.",
              "skip count by 2s, 5s or 10s to find how many altogether."],
    li_notes=G.li_notes("making equal groups (Foundation, VC2MFN06)",
                        "naming the groups and the size (VC2M1N06)",
                        "skip counting to find the total (VC2M1A01)"),
    word_a="Equal groups",
    word_b="Skip count",
    mini_a=mini_groups,
    mini_b=mini_skip,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_groups,
    vocab_b=vocab_skip,
    explore_title="Skip Count the Groups",
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Equal Groups",
                          "Scrapbooks, unifix cubes, counters",
                          ["Draw the groups.", "Check they are equal.",
                           "Skip count."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("8 tables. 10 chairs at each table. How many chairs?",
                    "Kim had 3 groups of 10. She counted 3, 6, 9 and said 9. Find "
                    "her mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "how many chairs.", "find Kim's mistake and fix it.",
        "(1) 80 chairs: 10, 20, 30, 40, 50, 60, 70, 80. (2) Kim counted by the "
        "number of groups. Count by 10s: 10, 20, 30.",
        "they start Session 4 on the floor with plates and counters.",
        "Session 4's Do Now has the same mistake with new numbers - sit with them."),
    reflect_criteria=["I can make groups with the same number in each.",
                      "I can say how many groups and how many in each.",
                      "I can skip count by 2s, 5s or 10s to find how many."],
    reflect_question="Turn and tell: how do you find how many in equal groups? What "
                     "will you do next time?",
    reflect_notes=G.reflect_notes("Next session: sharing equally."),
)
