"""
DCE MODEL EXAMPLE - Grade 2 Session 1: Choose the Operation.

Core: VC2M2N06 (choose calculation strategies for additive and multiplicative
situations), VC2M2N04, VC2M2N05. Floor: VC2M1N06 (equal sharing and grouping
with diagrams). Ceiling: VC2M3N08 (two operations, a missing number).

The story, not the numbers, tells you the operation: joining is add, taking
away is take away, equal groups with the total missing is multiply, equal
groups with the total known is divide.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _wp_vis as W
import _dce2 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

# ======================================================================================
# Daily Review - division: sharing equally (Week 8)
# ======================================================================================


def _plates(n, per):
    def draw(sl, x, y, w, h):
        G.groups(sl, x + 0.10, y + 0.05, n, per, d=0.85, dot=0.14, gap=0.14)
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Share It Equally",
        "Share fairly. Every plate gets the same. Answer on your whiteboard.",
        [
            {"q": "6 shared between 2 plates.", "a": "3 each",
             "draw": _plates(2, 3)},
            {"q": "8 shared between 4 plates.", "a": "2 each",
             "draw": _plates(4, 2)},
            {"q": "10 shared between 2 plates.", "a": "5 each"},
            {"q": "12 shared between 3 plates.", "a": "4 each"},
        ],
        "Sharing equally, from last week.",
        ["Uneven plates (5 and 3 for 8). Fair means the same on every plate:",
         "deal one at a time, then recount one plate."])


# ======================================================================================
# Number Fluency - addition, tens and ones with renaming
# ======================================================================================

FLUENCY_FOCUS = "Addition"
DOTS = G.dots_row

FLUENCY_MODEL = dict(
    title="I Do: 27 + 15",
    base=G.margins("Addition"),
    steps=[
        ("Draw", "Q1: 27 + 15. Draw 27: 2 tens sticks and 7 dots. Draw 15 under it.",
         [("t", 2, 0, "Q1", SQ), ("stick", 2, 1), ("stick", 2, 2)] + DOTS(2, 3, 9)
         + [("stick", 3, 1)] + DOTS(3, 3, 7)),
        ("Rename", "12 ones! Ring 10 ones. RENAME them: 10 ones = 1 ten.",
         [("ring", 2, 3, 3, 7, RED), ("stick", 4, 1, RED),
          ("t", 4, 2, "1 ten", {"span": 3, "align": "l", "size": 15, "color": RED})]),
        ("Count", "Count the tens: 10, 20, 30, 40. Then the ones: 41, 42.",
         [("t", 4, 6, "4 tens 2 ones", {"span": 6, "align": "l", "size": 15,
                                       "color": RED})]),
        ("Write", "Write it: 27 + 15 = 42. Box the answer.",
         cells(6, 1, "27+15=42") + [("box", 6, 7, 8)]),
    ],
    notes=[
        "SAY:",
        "- Watch me add 27 and 15. I draw it, then I write it.",
        "- 27 is 2 tens and 7 ones: 2 sticks and 7 dots. 15 is 1 stick and 5",
        "  dots.",
        "- The ones make 12. 10 ones make a ten, so I ring 10 and RENAME them as",
        "  1 ten stick.",
        "- Now 4 tens and 2 ones. 42.",
        "",
        "DO:",
        "- Point to each stick as you count the tens.",
        "",
        "CLICK 1 - draw 27 and 15.",
        "CLICK 2 - ring 10 ones and rename them as 1 ten.",
        "CLICK 3 - count: 4 tens 2 ones.",
        "CLICK 4 - write 27 + 15 = 42 and box it.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry: the ten ones are still there, now counted as",
        "1 ten.",
        "",
        "ANIMATION: 4 clicks reveal the steps in order.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 36 + 18",
    base=G.margins("Addition"),
    steps=[
        ("Draw", "Draw 36: 3 sticks, 6 dots. Draw 18 under it: 1 stick, 8 dots.",
         [("t", 2, 0, "Q1", SQ)] + [("stick", 2, c) for c in (1, 2, 3)]
         + DOTS(2, 4, 9) + [("stick", 3, 1)] + DOTS(3, 4, 11)),
        ("Rename", "14 ones. Ring 10 and rename them as 1 ten.",
         [("ring", 2, 4, 3, 8, RED), ("stick", 4, 1, RED),
          ("t", 4, 2, "1 ten", {"span": 3, "align": "l", "size": 15, "color": RED})]),
        ("Count", "5 tens and 4 ones: 54.",
         [("t", 4, 6, "5 tens 4 ones", {"span": 6, "align": "l", "size": 15,
                                       "color": RED})]),
        ("Write", "36 + 18 = 54.", cells(6, 1, "36+18=54") + [("box", 6, 7, 8)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. 36 plus 18. Draw it on your whiteboard like mine.",
        "- Ring 10 ones and rename them as a ten.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - 36 and 18 drawn.",
        "CLICK 2 - 10 ones renamed as 1 ten.",
        "CLICK 3 - 5 tens 4 ones.",
        "CLICK 4 - 36 + 18 = 54.",
        "",
        "WATCH FOR:",
        "- 414: the 14 ones written down without renaming.",
        "",
        "ANIMATION: 4 clicks reveal the steps in order.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Add Tens and Ones",
    worked_steps=[
        ("", "", [("stick", 0, 1), ("stick", 0, 2)] + DOTS(0, 3, 8) + DOTS(1, 3, 9)),
        ("", "", [("ring", 0, 3, 1, 7, RED), ("stick", 2, 1, RED),
                  ("t", 2, 2, "1 ten", {"span": 3, "align": "l", "size": 13,
                                        "color": RED})]),
        ("", "", cells(4, 1, "26+7=33") + [("box", 4, 6, 7)]),
    ],
    caption="26 + 7 = 33",
    hints=["13 ones: ring 10, rename as 1 ten.", "Count the tens, then the ones.",
           "Check: 33 - 7 = 26."],
    questions=[("23 + 14", "37"), ("31 + 25", "56"), ("35 + 8", "43"),
               ("38 + 15", "53"), ("45 + 27", "72"), ("56 + 36", "92")],
    note_lines=[
        "SAY:",
        "- On whiteboards, one at a time. Six questions, each a little harder.",
        "- Draw sticks and dots, ring 10 ones when you can, then write it.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 when done.",
        "- Reveal the answers one at a time. Tick or fix.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Questions 1 and 2 have no renaming (a confidence start). From 3 on,",
        "every one renames 10 ones as 1 ten.",
    ],
)


# ======================================================================================
# Launch - same numbers, four stories
# ======================================================================================

STORIES = [
    ("12 red and 3 blue pencils. How many pencils?", "add: 15"),
    ("12 pencils. 3 get lost. How many are left?", "take away: 9"),
    ("3 boxes with 12 pencils in each. How many?", "multiply: 36"),
    ("12 pencils shared into 3 cups. How many in each?", "divide: 4"),
]


def launch(prs):
    def draw(sl):
        steps = []
        for i, (story, answer) in enumerate(STORIES):
            y = 2.15 + i * 1.05
            V.panel(sl, 0.60, y, 12.15, 0.90)
            textbox(sl, 0.80, y, 7.90, 0.90, story, size=21, bold=True, color=BLACK,
                    anchor=G.MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda y=y, answer=answer: [textbox(
                sl, 8.90, y, 3.70, 0.90, answer, size=24, bold=True, color=GREEN,
                anchor=G.MSO_ANCHOR.MIDDLE)]))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.60, 6.40, 12.15,
            "The numbers do not tell you what to do. The story does.", size=20,
            h=0.56)))
        return steps

    return G.built(
        prs, "Same Numbers, Four Stories", "turntalk", draw,
        [
            "SAY:",
            "- Every story uses 12 and 3. Which operation does each one need?",
            "- Turn and tell your partner. 40 seconds.",
            "",
            "DO:",
            "- Reveal one at a time. Cold call a pair for each: what is happening",
            "  in that story?",
            "",
            "CLICK 1 - joining: add, 15.",
            "CLICK 2 - some go: take away, 9.",
            "CLICK 3 - equal groups, total missing: multiply, 36.",
            "CLICK 4 - sharing a total: divide, 4.",
            "CLICK 5 - the big idea for today.",
            "",
            "TEACHER NOTES:",
            "Students do not need to solve 3 x 12 yet - naming the operation is the",
            "point. Accept 12 + 12 + 12 for the third story.",
        ],
        prompt="Same numbers. Four different stories.")


# ======================================================================================
# Vocabulary - operation, equal groups
# ======================================================================================

def mini_operation(sl, cx, top, cw, ch):
    made = []
    for i, sym in enumerate(("+", "-", "x", "÷")):
        made += G.op_chip(sl, cx - 1.70 + i * 0.90, top + 0.70, sym, 0.70)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "what we do to the numbers",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_groups(sl, cx, top, cw, ch):
    G.groups(sl, cx - 1.55, top + 0.55, 3, 3, d=0.90, dot=0.15, gap=0.20)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "the same in every group",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Operation: what we do to the numbers. Add, take away, multiply, divide.",
    "- Equal groups: the same number in every group.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Operation comes from VC2M2N06 (choose calculation strategies); equal",
    "grouping from VC2M2N05.",
]


def vocab_operation(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.40, 4.90, 0.60, "5 packs of 4 stickers",
                size=22, bold=True, color=BLACK)
        G.op_chip(sl, x + 2.20, y + 1.25, "x", 0.90)
        textbox(sl, x + 0.20, y + 2.25, 4.90, 0.50, "equal groups: multiply",
                size=20, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.40, 4.90, 0.60, "5 packs of 4 stickers",
                size=22, bold=True, color=BLACK)
        G.op_chip(sl, x + 2.20, y + 1.25, "+", 0.90, fill=RED)
        textbox(sl, x + 0.20, y + 2.25, 4.90, 0.50, "5 + 4 = 9: wrong operation",
                size=20, bold=True, color=RED)

    return G.vocab(
        prs, "Operation",
        "The operation is what we do to the numbers: add, take away, multiply or "
        "divide.",
        ["The story has equal groups,", "so we multiply: 20."],
        ["Adding the two numbers we see", "does not match the story."],
        example, nonexample,
        ["The operation is what we do to the numbers.",
         "Example: 5 packs of 4 is equal groups, so multiply. 20 stickers.",
         "Non-example: 5 plus 4 is 9. That just adds the numbers we see. The",
         "  story is not doing that."],
        "Ask: why is 9 wrong? Turn and tell. Expect: there are 5 packs, not 5 "
        "stickers.")


def vocab_groups(prs):
    def example(sl, x, y, w, h):
        G.groups(sl, x + 0.55, y + 0.55, 3, 4, d=1.25, dot=0.20, gap=0.30)

    def nonexample(sl, x, y, w, h):
        made = G.groups(sl, x + 0.55, y + 0.55, 1, 4, d=1.25, dot=0.20)
        made += G.groups(sl, x + 2.10, y + 0.55, 1, 2, d=1.25, dot=0.20)
        made += G.groups(sl, x + 3.65, y + 0.55, 1, 6, d=1.25, dot=0.20)
        return made

    return G.vocab(
        prs, "Equal groups",
        "Equal groups have the same number in every group.",
        ["3 groups of 4.", "Every group has 4."],
        ["4, 2 and 6.", "Not equal - we cannot multiply."],
        example, nonexample,
        ["Equal groups: every group has the same number.",
         "Example: 3 groups of 4. Non-example: 4, 2 and 6 - not the same, so",
         "  not equal groups."],
        "Ask: how could we make the non-example equal? Boards. Write it... chin "
        "it... show me. Expect: 4 in each.")


# ======================================================================================
# I Do - what is the story doing? then read, choose, draw, write, check
# ======================================================================================

ROWS = [("Joining two amounts", "add", "+"),
        ("Some go away", "take away", "-"),
        ("Equal groups, find the total", "multiply", "x"),
        ("Equal groups, the total is known", "divide", "÷")]


def i_do_1(prs):
    def draw(sl):
        steps = []
        for i, (doing, op, sym) in enumerate(ROWS):
            y = 2.10 + i * 1.05

            def row(y=y, doing=doing, op=op, sym=sym, i=i):
                made = [V.panel(sl, 0.60, y, 12.15, 0.90)]
                made.append(textbox(sl, 0.85, y, 6.20, 0.90, doing, size=22, bold=True,
                                    color=BLACK, anchor=G.MSO_ANCHOR.MIDDLE))
                made += G.op_chip(sl, 7.30, y + 0.10, sym, 0.70,
                                  fill=(G.TEAL, ORANGE, BLUE, G.PURPLE)[i])
                made.append(textbox(sl, 8.25, y, 4.20, 0.90, op, size=24, bold=True,
                                    color=GREEN, anchor=G.MSO_ANCHOR.MIDDLE))
                return made
            steps.append(capture(sl, row))
        return steps

    return G.built(
        prs, "I Do: What Is the Story Doing?", "teacher", draw,
        [
            "SAY:",
            "- Here is my secret: I ask what is happening in the story.",
            "- Two amounts come together: that is add.",
            "- Some go away - eaten, lost, fly away: that is take away.",
            "- Equal groups and I need the total: that is multiply.",
            "- Equal groups and I already know the total: that is divide.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is happening? Joining, going away, or equal groups?",
            "- Do I know the total already?",
            "",
            "CHECK (mid-model): before click 4 - boards: 15 shared into 3 bags. Is",
            "the total known? Write it... chin it... show me. Expect: yes, 15.",
            "",
            "CLICK 1 - joining: add.",
            "CLICK 2 - some go away: take away.",
            "CLICK 3 - equal groups, total missing: multiply.",
            "CLICK 4 - equal groups, total known: divide.",
            "",
            "TEACHER NOTES:",
            "Teach the action, not keywords: each and left appear in every kind of",
            "story. This table stays up on the wall all week.",
        ],
        prompt="Ask: what is happening? That tells you the operation.")


def i_do_2(prs):
    def draw(sl):
        G.story_card(sl, "20 children make teams of 5. How many teams?")
        groups = []

        def picture():
            made = []
            for g in G.groups(sl, 7.10, 2.75, 4, 5, d=1.15, dot=0.18, gap=0.20,
                              colour=BLUE):
                made += g
            made.append(textbox(sl, 7.10, 3.98, 5.20, 0.40, "4 teams of 5", size=18,
                                bold=True, color=CHALK, align=PP_ALIGN.CENTER))
            return made

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Read it twice. 20 children is the total.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.35, 2, "Choose: equal teams, total known. Divide.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.15, 3, "Draw: groups of 5 until all 20 are used.")
                + picture()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.95, 4, "Write it: 20 ÷ 5 = 4 teams.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.75, 5, "Check with the opposite: 4 x 5 = 20. Yes!")
                + V.answer_banner(sl, 7.10, 5.75, 5.65, "4 teams", size=26,
                                  h=0.66)),
        ]

    return G.built(
        prs, "I Do: Read, Choose, Draw, Write, Check", "teacher", draw,
        [
            "SAY:",
            "- Watch me use the five steps.",
            "- Read: 20 children is the total. Teams of 5 are equal groups.",
            "- Choose: I know the total, and I need the number of teams. Divide.",
            "- Draw: I draw groups of 5 until I have used all 20. 4 groups.",
            "- Write: 20 divided by 5 is 4.",
            "- Check with the opposite: 4 teams of 5 is 20. It matches.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is happening? Do I know the total?",
            "- Does my drawing use every child?",
            "- Does the opposite fact give me back the total?",
            "",
            "CHECK (mid-model): before click 4 - boards: how many teams did I",
            "draw? Write it... chin it... show me. Expect 4.",
            "",
            "CLICK 1 - read.",
            "CLICK 2 - choose: divide.",
            "CLICK 3 - draw 4 groups of 5.",
            "CLICK 4 - write 20 divided by 5 = 4.",
            "CLICK 5 - check with 4 x 5 = 20, and the answer.",
            "",
            "TEACHER NOTES:",
            "Point to the Our Week questions as you go: what is happening? which",
            "operation? draw it, write it, check it. Hands on: 20 counters on the",
            "table, students group them in 5s with you.",
        ])


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        made = []
        dots = G.array(sl, 1.10, 3.30, 3, 8, dot=0.30, gap=0.12, colour=BLUE)
        flat = [d for row in dots for d in row]
        made += flat
        made += G.strike(sl, flat[-4:])
        made.append(textbox(sl, 5.00, 3.30, 7.40, 1.20,
                            ["24 children. 4 go away (crossed out).",
                             "Some go away: take away."], size=20, bold=True,
                            color=CHALK))
        return made

    return G.hinge(
        prs, "Which number sentence matches?",
        "There are 24 children in the class. 4 are away. How many are here?",
        ["24 - 4", "24 ÷ 4", "24 + 4", "4 x 6"], reveal,
        ("A: 24 - 4 = 20 children are here.", 4.75),
        "Choosing from the numbers, not the story",
        "B picks 24 and 4 because 24 divided by 4 is a known fact. But nobody is "
        "shared into groups - 4 children are away. Some go away, so take away.",
        2, "I know it is take away because ...", "A", "Bs",
        teacher=["Decision point 1: the story, not the numbers, picks the",
                 "operation."])


def reteach_1(prs):
    def draw(sl):
        parts = W.ppw(sl, 1.30, 2.60, 10.60, 24, 20, 4, hide="a", h=0.70, size=26,
                      a_label="here", b_label="away", whole_label="the whole class")
        del parts
        textbox(sl, 1.30, 4.40, 10.60, 0.60,
                "We know the whole (24) and one part (4). Take away to find the "
                "other part.", size=21, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "24 - 4 = 20 children are here.",
                        size=26, h=0.70)

    return G.reteach(
        prs, "Act It Out", "24 children. 4 go home sick. Act it, then draw the bar.",
        draw,
        ["Let's act it out with counters: 24 counters is the class.",
         "4 go away - I slide them off. How many are left? That is take away.",
         "The bar shows it: the whole class, the part away, the part here."],
        ["Hands on: 24 counters per pair. Slide 4 away and count the rest.",
         "Try next on boards: 18 birds, 5 fly off. Number sentence? Expect",
         "18 - 5 = 13."])


# ======================================================================================
# We Do - stickers (multiply), cherries (take away)
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        G.story_card(sl, "There are 5 packs with 4 stickers in each. How many "
                         "stickers?")

        def pic():
            made = []
            for g in G.groups(sl, 6.70, 2.70, 5, 4, d=1.05, dot=0.18, gap=0.15,
                              colour=ORANGE):
                made += g
            return made

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Equal groups. Total missing: multiply.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.45, 2, "Draw 5 packs of 4.") + pic()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.35, 3, "Write it: 5 x 4 = 20, or 4 + 4 + 4 + 4 + 4.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.25, 4, "Check: 20 ÷ 4 = 5 packs. Yes!")
                + V.answer_banner(sl, 6.70, 4.35, 6.05, "20 stickers", size=26,
                                  h=0.66)),
        ]

    return G.built(
        prs, "We Do: Stickers", "whiteboard", draw,
        [
            "SAY:",
            "- I will do step 1. Equal packs, and I need the total. Multiply.",
            "- Your turn: draw the packs and write the number sentence on your",
            "  board. Write it... chin it... show me.",
            "- How will you check it? Turn and tell.",
            "",
            "DO:",
            "- Teacher does step 1; students do steps 2 to 4 on boards.",
            "- After step 3, cold call: How did you find the total? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is 20 because ...",
            "",
            "CLICK 1 - choose: multiply (teacher).",
            "BEFORE CLICK 2 - boards: draw and write.",
            "CLICK 2 - 5 packs of 4.",
            "CLICK 3 - 5 x 4 = 20.",
            "CLICK 4 - the check and the answer.",
            "",
            "TEACHER NOTES:",
            "Faded example: the teacher does the first step only. Accept repeated",
            "addition (VC2M2A04) as the number sentence.",
        ])


def we_do_2(prs):
    def draw(sl):
        G.story_card(sl, "There were 35 cherries in a bowl. We ate 12. How many "
                         "are left?")

        def pic():
            parts = G.tens_ones(sl, 7.00, 2.85, 3, 5, unit=0.34)
            return (parts["tens"] + parts["ones"]
                    + G.strike(sl, parts["tens"][2:3] + parts["ones"][3:5]))

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Some go away (we ate them): take away.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.45, 2, "Draw 35, cross out 1 ten and 2 ones.") + pic()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.35, 3, "Write it: 35 - 12 = 23.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.25, 4, "Check: 23 + 12 = 35. Yes!")
                + V.answer_banner(sl, 7.00, 4.35, 5.75, "23 cherries", size=26,
                                  h=0.66)),
        ]

    return G.built(
        prs, "We Do: Cherries", "whiteboard", draw,
        [
            "SAY:",
            "- What is happening? Thumbs up if it is take away, voices off.",
            "- Draw it and write it on your board. Tens, then ones. Write it...",
            "  chin it... show me.",
            "- Check it by adding back. Write it... chin it... show me.",
            "",
            "DO:",
            "- Students do every step; reveal each after the boards are scanned.",
            "- After step 3, cold call: How did you take away 12? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is 23 because ...",
            "",
            "CLICK 1 - take away.",
            "CLICK 2 - 35 drawn, 1 ten and 2 ones crossed out.",
            "CLICK 3 - 35 - 12 = 23.",
            "CLICK 4 - check by adding back, and the answer.",
            "",
            "TEACHER NOTES:",
            "Fully faded: students lead. The check is the add, so every student",
            "meets the fact family.",
        ])


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        made = []
        for g in G.groups(sl, 1.20, 3.25, 5, 6, d=1.10, dot=0.17, gap=0.25,
                          colour=BLUE):
            made += g
        made.append(textbox(sl, 8.10, 3.35, 4.40, 1.10,
                            ["5 cups, 6 in each.", "Total known: divide."],
                            size=20, bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "Pencils in cups",
        "30 pencils are shared into 5 cups. How many in each cup?",
        ["25", "35", "6", "150"], reveal,
        ("C: 30 ÷ 5 = 6 in each cup. Check: 6 x 5 = 30.", 4.65),
        "Seeing 5 and taking it away",
        "A takes 5 away from 30. But no pencils go away: all 30 are shared into 5 "
        "equal cups. Equal groups with the total known means divide.",
        3, "I know it is 6 because ...", "C", "As",
        teacher=["Decision point 2: choose, solve and check without help."])


def reteach_2(prs):
    def draw(sl):
        for g in G.groups(sl, 2.70, 2.60, 3, 5, d=1.70, dot=0.26, gap=0.60,
                          colour=ORANGE):
            pass
        textbox(sl, 1.30, 4.55, 10.60, 0.60,
                "Deal one at a time onto each plate until all 15 are used.",
                size=21, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "15 ÷ 3 = 5 on each plate.", size=26,
                        h=0.70)

    return G.reteach(
        prs, "Deal It Out", "15 biscuits shared onto 3 plates.", draw,
        ["Sharing means dealing out: one for you, one for you, one for you.",
         "Keep going until they are all gone, then count one plate."],
        ["Hands on: 15 counters and 3 paper plates per pair.",
         "Try next on boards: 12 shared onto 4 plates. Expect 3 each."])


# ======================================================================================
# Summarise - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    # Empty plates: students deal the apples themselves.
    for g in G.groups(sl, x + 0.40, y, 2, 0, d=0.80, dot=0.13, gap=0.30):
        pass


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "17 boys and 8 girls. How many children?", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Joining: add.  17 + 8 = 25", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Check: 25 - 8 = 17. 25 children.", size=15,
            bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your scrapbook. Start with the green Enabler.",
    "- Every question: what is happening? Choose the operation, draw it, write",
    "  it, check it - like the worked example.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose B in Hinge 1.",
    "- Hands on: counters on every table.",
    "- Enabling Scaffold: the plates and bars drawn. Core Template: the",
    "  five-step frame for each Core story.",
    "- Point back to the Our Week questions.",
    "- Feedback names the step: You asked what was happening first - that is",
    "  why you chose take away.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 4 each  (b) 6 lollies  (c) 7 birds.",
    "Core: (d) multiply, 4 x 5 = 20  (e) divide, 16 divided by 2 = 8 each",
    "(f) take away, 18 - 9 = 9 cars.",
    "Extension: (g) 10 x 4 = 40 seats, 40 - 26 = 14 empty  (h) 7.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) answered 14: took 2 away instead of sharing.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Choose the Operation",
        "First, ask what is happening.   Next, choose the operation and draw it.   "
        "Then, write it and check it.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.85, q_size=16,
                     a_size=15, questions=[
                         ("8 apples shared on 2 plates. How many each?", "4 each"),
                         ("3 bags, 2 lollies in each. How many lollies?",
                          "6 lollies"),
                         ("10 birds. 3 fly away. How many left?", "7 birds"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[
                      ("4 vases, 5 flowers in each. How many?",
                       "multiply: 4 x 5 = 20"),
                      ("16 stickers shared by 2 friends. How many each?",
                       "divide: 8 each"),
                      ("18 cars. 9 drive away. How many are left?",
                       "take away: 9 cars"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("A bus has 10 rows of 4 seats. 26 children get on. How many seats "
             "are empty?", "40 seats, 14 empty"),
            ("? x 5 = 35", "7"),
            ("? - 8 = 12", "20"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    resource_key=1,
    lesson_label="Lesson 1",
    topic="Worded Problems: Choose the Operation",
    header_notes=[
        "SAY:",
        "- This week we put add, take away, multiply and divide together.",
        "- Today: how do we know which one a story needs?",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 1 of 5. The story, not the numbers, picks the",
        "operation. Sessions 2 to 5 build on this every day.",
        "",
        "PRIOR KNOWLEDGE: equal sharing (Level 1). If this feels new to some",
        "students, the re-teach slides start from acting it out.",
        "",
    ] + F.dce_timing() + [
        "Short of time: keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (story not numbers), Hinge 2 (choose, solve and",
        "check), Exit Ticket.",
    ],
    review_focus="Division: Sharing Equally",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Sharing equally.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from last week. About 5 minutes.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Addition"),
    launch_title="Prior Knowledge: Same Numbers, Four Stories",
    launch_materials="Counters, whiteboards",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard. Counters on the table.",
        "",
        "DO:",
        "- 20 counters per pair for the I Do.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 1)),
    intention="We are learning to choose the operation to solve a worded problem.",
    criteria=["say what is happening in the story.",
              "choose add, take away, multiply or divide.",
              "solve it and check my answer."],
    li_notes=G.li_notes("retelling the story (Level 1, VC2M1N06)",
                        "choosing the operation (VC2M2N06)",
                        "solving and checking with the opposite fact (VC2M2N05)"),
    word_a="Operation",
    word_b="Equal groups",
    mini_a=mini_operation,
    mini_b=mini_groups,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_operation,
    vocab_b=vocab_groups,
    explore_title="Choose the Operation",
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Choose the Operation",
                          "Scrapbooks, counters, whiteboards",
                          ["Ask what is happening.",
                           "Choose the operation and draw it.",
                           "Write it and check it."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("12 eggs in 3 nests, the same in each. Which operation? How "
                    "many in each nest?",
                    "15 cherries. We ate 6. Sam wrote 15 + 6 = 21. Find the "
                    "mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "the operation and the answer.", "find Sam's mistake and fix it.",
        "(1) divide: 4 in each nest. (2) We ate some, so take away: 15 - 6 = 9.",
        "share-it pictures in Session 2's Do Now; sit with them at the We Do.",
        "they join the re-teach group in Session 2 (act it out)."),
    reflect_criteria=["I can say what is happening in the story.",
                      "I can choose add, take away, multiply or divide.",
                      "I can solve it and check my answer."],
    reflect_question="Turn and talk: what question do you ask first? What will "
                     "you do next time?",
    reflect_notes=G.reflect_notes("Next session: stories with two steps."),
)
