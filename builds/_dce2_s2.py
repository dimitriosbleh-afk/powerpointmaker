"""
DCE MODEL EXAMPLE - Grade 2 Session 2: Two-Step Worded Problems.

Core: VC2M2N06 (practical additive and multiplicative situations), VC2M2N05,
VC2M2A04 (multiplication as repeated addition). Floor: VC2M1N06. Ceiling:
VC2M3N08 (formulate with number sentences), VC2M3A03 (3s and 4s facts).

Step 1 finds the hidden number the question needs; step 2 uses it.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _wp_vis as W
import _dce2 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

DOTS = G.dots_row


# ======================================================================================
# Daily Review - division: equal groups; Do Now - Session 1
# ======================================================================================

def _rings(n, per):
    def draw(sl, x, y, w, h):
        G.groups(sl, x + 0.10, y + 0.05, n, per, d=0.85, dot=0.14, gap=0.14,
                 colour=BLUE)
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Equal Groups",
        "How many groups? Count the rings. Answer on your whiteboard.",
        [
            {"q": "8 in groups of 2?", "a": "4 groups",
             "draw": _rings(4, 2)},
            {"q": "9 in groups of 3?", "a": "3 groups",
             "draw": _rings(3, 3)},
            {"q": "10 in groups of 5?", "a": "2 groups"},
            {"q": "12 in groups of 2?", "a": "6 groups"},
        ],
        "Equal groups, from last week.",
        ["Writing how many in each group (2) instead of how many groups (4).",
         "Point to the rings: we count the rings."])


def do_now(prs):
    return G.do_now(
        prs, "Choose the Operation",
        [
            {"q": "18 birds. 6 fly away. Which operation? How many left?",
             "a": "take away: 12"},
            {"q": "Kim says 4 bags of 3 apples is 4 + 3 = 7. Fix it.",
             "a": "multiply: 4 x 3 = 12"},
        ],
        [
            "SAY:",
            "- Do Now, from earlier this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - some fly away: take away, 12.",
            "CLICK 2 - Kim added the numbers she saw. 4 bags of 3 is equal groups:",
            "  multiply, 12.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 1's exit ticket error (adding the numbers you see).",
        ])


# ======================================================================================
# Number Fluency - subtraction, tens and ones with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="I Do: 42 - 17",
    base=G.margins("Subtraction"),
    steps=[
        ("Draw", "Q1: 42 - 17. Draw 42: 4 tens sticks and 2 dots.",
         [("t", 2, 0, "Q1", SQ)] + [("stick", 2, c) for c in (1, 2, 3, 4)]
         + DOTS(2, 5, 6)),
        ("Rename", "Only 2 ones - I need 7. RENAME 1 ten as 10 ones.",
         [("x", 2, 4)] + DOTS(3, 5, 9, G.RED) + DOTS(4, 5, 9, G.RED)),
        ("Take", "Take away 17: cross out 1 ten and 7 ones.",
         [("x", 2, 3), ("x", 2, 5), ("x", 2, 6)] + [("x", 3, c) for c in range(5, 10)]),
        ("Write", "2 tens and 5 ones are left. 42 - 17 = 25.",
         cells(6, 1, "42-17=25") + [("box", 6, 7, 8)]),
    ],
    notes=[
        "SAY:",
        "- Watch me take 17 away from 42. I draw it first.",
        "- 42 is 4 tens and 2 ones. I need to take 7 ones, but I only have 2.",
        "- So I RENAME 1 ten as 10 ones: cross out a stick, draw 10 dots.",
        "- Now I take away 1 ten and 7 ones. 2 tens and 5 ones are left: 25.",
        "",
        "DO:",
        "- Count the ones aloud after renaming: 12 ones.",
        "",
        "CLICK 1 - draw 42.",
        "CLICK 2 - rename 1 ten as 10 ones.",
        "CLICK 3 - cross out 1 ten and 7 ones.",
        "CLICK 4 - write 42 - 17 = 25.",
        "",
        "TEACHER NOTES:",
        "Say rename, never borrow. The ten is not gone - it is 10 ones now.",
        "",
        "ANIMATION: 4 clicks reveal the steps in order.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 53 - 28",
    base=G.margins("Subtraction"),
    steps=[
        ("Draw", "Draw 53: 5 sticks and 3 dots.",
         [("t", 2, 0, "Q1", SQ)] + [("stick", 2, c) for c in range(1, 6)]
         + DOTS(2, 6, 8)),
        ("Rename", "Only 3 ones. Rename 1 ten as 10 ones.",
         [("x", 2, 5)] + DOTS(3, 6, 10, G.RED) + DOTS(4, 6, 10, G.RED)),
        ("Take", "Cross out 2 tens and 8 ones.",
         [("x", 2, 4), ("x", 2, 3)] + [("x", 2, c) for c in (6, 7, 8)]
         + [("x", 3, c) for c in range(6, 11)]),
        ("Write", "53 - 28 = 25.", cells(6, 1, "53-28=25") + [("box", 6, 7, 8)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. 53 take away 28. Draw it on your whiteboard.",
        "- Not enough ones? Rename a ten.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - 53 drawn.",
        "CLICK 2 - 1 ten renamed as 10 ones.",
        "CLICK 3 - 2 tens and 8 ones crossed out.",
        "CLICK 4 - 53 - 28 = 25.",
        "",
        "WATCH FOR:",
        "- 35: took 3 from 8 in the ones instead of renaming.",
        "",
        "ANIMATION: 4 clicks reveal the steps in order.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Take Away Tens and Ones",
    worked_steps=[
        ("", "", [("stick", 0, c) for c in (1, 2, 3)] + DOTS(0, 4, 5)),
        ("", "", [("x", 0, 3)] + DOTS(1, 4, 8, G.RED) + DOTS(2, 4, 8, G.RED)),
        ("", "", [("x", 0, 2), ("x", 0, 4), ("x", 0, 5), ("x", 1, 4), ("x", 1, 5),
                  ("x", 1, 6)]),
        ("", "", cells(4, 1, "32-15=17") + [("box", 4, 7, 8)]),
    ],
    caption="32 - 15 = 17",
    hints=["2 ones: rename 1 ten as 10 ones.", "Cross out 1 ten and 5 ones.",
           "Check: 17 + 15 = 32."],
    questions=[("38 - 15", "23"), ("56 - 24", "32"), ("33 - 8", "25"),
               ("42 - 16", "26"), ("61 - 27", "34"), ("75 - 38", "37")],
    note_lines=[
        "SAY:",
        "- On whiteboards, one at a time. Six questions, each a little harder.",
        "- Draw it, rename a ten when you need more ones, cross out, write it.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 when done.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Questions 1 and 2 need no renaming. From 3 on, every one renames 1 ten.",
    ],
)


# ======================================================================================
# Launch - what do we need first?
# ======================================================================================

def launch(prs):
    def draw(sl):
        G.story_card(sl, "3 bags with 4 apples in each. We eat 5 apples. How many "
                         "apples are left?")

        def bags():
            made = []
            for g in G.groups(sl, 1.30, 2.70, 3, 4, d=1.30, dot=0.22, gap=0.40,
                              colour=RED):
                made += g
            return made

        return [
            capture(sl, lambda: bags() + [textbox(
                sl, 6.20, 2.80, 6.50, 0.60, "Can we take 5 away yet?", size=22,
                bold=True, color=BLACK)]),
            capture(sl, lambda: [textbox(
                sl, 6.20, 3.45, 6.50, 1.10,
                ["Not yet! First we need the hidden number:",
                 "how many apples altogether?"], size=20, bold=True, color=ORANGE)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 5.20, 12.15,
                "Two-step problems hide a number. Find it first.", size=21, h=0.60)),
        ]

    return G.built(
        prs, "What Do We Need First?", "turntalk", draw,
        [
            "SAY:",
            "- Read the story with me. Everyone, together, on three.",
            "- Turn and tell: can we take 5 away straight away? What do we need",
            "  to know first?",
            "",
            "DO:",
            "- Cold call two pairs. Expect: how many apples there are altogether.",
            "",
            "CLICK 1 - the 3 bags and the question.",
            "CLICK 2 - the hidden number.",
            "CLICK 3 - today's big idea.",
            "",
            "TEACHER NOTES:",
            "Do not solve it yet - it is the I Do.",
        ],
        prompt="Read it. What do we need to know first?")


# ======================================================================================
# Vocabulary - step, total
# ======================================================================================

def mini_step(sl, cx, top, cw, ch):
    G.op_chip(sl, cx - 1.35, top + 0.65, "1", 0.80, fill=ORANGE)
    W._rect(sl, cx - 0.40, top + 1.00, 0.80, 0.10, CHALK, line=None)
    G.op_chip(sl, cx + 0.55, top + 0.65, "2", 0.80, fill=BLUE)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "one part of the job", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_total(sl, cx, top, cw, ch):
    W.ppw(sl, cx - 1.60, top + 0.55, 3.20, 12, 8, 4, hide=None, h=0.45, size=16)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "all of them together", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Step: one part of the job. Two-step problems have two parts.",
    "- Total: all of them together.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "From VC2M2N06: represent situations and choose calculation strategies.",
]


def vocab_step(prs):
    def example(sl, x, y, w, h):
        G.op_chip(sl, x + 0.30, y + 0.40, "1", 0.70, fill=ORANGE)
        textbox(sl, x + 1.15, y + 0.45, 4.00, 0.60, "3 x 4 = 12 apples", size=20,
                bold=True, color=BLACK)
        G.op_chip(sl, x + 0.30, y + 1.45, "2", 0.70, fill=BLUE)
        textbox(sl, x + 1.15, y + 1.50, 4.00, 0.60, "12 - 5 = 7 left", size=20,
                bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        G.op_chip(sl, x + 0.30, y + 0.90, "?", 0.70, fill=RED)
        textbox(sl, x + 1.15, y + 0.95, 4.00, 0.60, "4 - 5 = ?", size=24, bold=True,
                color=RED)

    return G.vocab(
        prs, "Step",
        "A step is one part of the job. A two-step problem needs two number "
        "sentences.",
        ["Step 1 finds the hidden total.", "Step 2 answers the question."],
        ["Jumping to the end with the", "numbers we see does not work."],
        example, nonexample,
        ["A step is one part of the job.",
         "Example: step 1, 3 bags of 4 is 12. Step 2, 12 take away 5 is 7.",
         "Non-example: 4 take away 5 - we skipped step 1, so it does not work."],
        "Ask: what did step 1 find? Fingers, voices off... show me. Expect: 12.")


def vocab_total(prs):
    def example(sl, x, y, w, h):
        for g in G.groups(sl, x + 0.50, y + 0.40, 3, 4, d=1.10, dot=0.18, gap=0.30,
                          colour=RED):
            pass
        textbox(sl, x + 0.30, y + 1.80, 4.80, 0.60, "Total: 12 apples", size=22,
                bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        for g in G.groups(sl, x + 2.00, y + 0.40, 1, 4, d=1.10, dot=0.18,
                          colour=RED):
            pass
        textbox(sl, x + 0.30, y + 1.80, 4.80, 0.60, "4 is one bag, not the total",
                size=20, bold=True, color=RED)

    return G.vocab(
        prs, "Total",
        "The total is how many altogether.",
        ["All 3 bags together: 12."], ["Only one bag: 4."],
        example, nonexample,
        ["The total is how many altogether.",
         "Example: all 3 bags together is 12. Non-example: 4 is only one bag."],
        "Ask: 2 bags of 5 - what is the total? Boards. Write it... chin it... show "
        "me. Expect 10.")


# ======================================================================================
# I Do - multiply, then take away
# ======================================================================================

def i_do(prs):
    def draw(sl):
        G.story_card(sl, "3 bags with 4 apples in each. We eat 5 apples. How many "
                         "are left?")

        def step1():
            made = []
            for g in G.groups(sl, 7.00, 2.70, 3, 4, d=1.05, dot=0.18, gap=0.25,
                              colour=RED):
                made += g
            return made

        def step2():
            parts = W.ppw(sl, 7.00, 4.25, 5.60, 12, 5, 7, hide="b", h=0.50, size=20,
                          a_label="eaten", b_label="left")
            return W.ppw_shapes(parts)

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Find the hidden number: how many apples?")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.40, 2, "Step 1: 3 bags of 4. 3 x 4 = 12 apples.")
                + step1()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.25, 3, "Step 2: we eat 5. 12 - 5 = 7.") + step2()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.10, 4, "Check: 7 + 5 = 12. Yes!")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 6.05, 12.15,
                                                "7 apples are left.", size=26,
                                                h=0.62)),
        ]

    return G.built(
        prs, "I Do: Multiply, Then Take Away", "teacher", draw,
        [
            "SAY:",
            "- Watch me solve a two-step problem.",
            "- I cannot take 5 away yet. I need the hidden number: the total.",
            "- Step 1: 3 bags of 4 is equal groups. 3 times 4 is 12 apples.",
            "- Step 2: we eat 5. Some go away, so take away. 12 take away 5 is 7.",
            "- Check: 7 and 5 make 12. My answer is 7 apples.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is the question asking? What do I need to know first?",
            "- Which operation for step 1? Which for step 2?",
            "- Does my answer make sense?",
            "",
            "CHECK (mid-model): before click 3 - boards: how many apples",
            "altogether? Write it... chin it... show me. Expect 12.",
            "",
            "CLICK 1 - find the hidden number.",
            "CLICK 2 - step 1: 3 x 4 = 12.",
            "CLICK 3 - step 2: 12 - 5 = 7.",
            "CLICK 4 - check.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "Point to the Our Week questions for each step. Hands on: 3 cups of 4",
            "counters at the front; remove 5.",
        ])


# ======================================================================================
# Hinge 1 + re-teach - what is step 1?
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        made = []
        for g in G.groups(sl, 1.20, 3.30, 4, 5, d=1.00, dot=0.16, gap=0.20,
                          colour=BLUE):
            made += g
        made.append(textbox(sl, 6.20, 3.35, 6.30, 1.10,
                            ["4 boxes of 5 = 20 pencils first.",
                             "Then 20 - 6 = 14."], size=20, bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "What is step 1?",
        "4 boxes with 5 pencils in each. We give away 6. How many are left?",
        ["5 - 6", "4 x 5 = 20", "4 + 5 = 9", "20 - 6"], reveal,
        ("B: find the total first. 4 x 5 = 20.", 4.65),
        "Adding the numbers you see",
        "C adds 4 and 5. But 4 is the number of boxes, not pencils. Equal boxes "
        "of 5 is multiply. D is step 2 - it uses 20 before we have found it.",
        2, "I know step 1 is ... because ...", "B", "Cs and Ds")


def reteach_1(prs):
    def draw(sl):
        for g in G.groups(sl, 2.00, 2.55, 4, 5, d=1.55, dot=0.24, gap=0.55,
                          colour=BLUE):
            pass
        textbox(sl, 1.30, 4.40, 10.60, 0.60,
                "Draw the boxes first. Count the total: 5, 10, 15, 20.", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "Step 1: 4 x 5 = 20 pencils.", size=26,
                        h=0.70)

    return G.reteach(
        prs, "Draw the Hidden Number", "4 boxes of 5 pencils. How many pencils?",
        draw,
        ["Before we give any away, how many pencils are there?",
         "Draw 4 boxes, 5 in each. Count by 5s: 5, 10, 15, 20."],
        ["Hands on: 4 cups and 20 counters.",
         "Try next on boards: 3 boxes of 5. Step 1? Expect 3 x 5 = 15."])


# ======================================================================================
# We Do - teams (multiply then add), juice boxes (divide then take away)
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        G.story_card(sl, "2 teams of 5 children play. 3 more children join. How "
                         "many are playing now?")
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "Step 1: 2 teams of 5. 2 x 5 = 10.")
                + [s for g in G.groups(sl, 7.20, 2.70, 2, 5, d=1.15, dot=0.18,
                                        gap=0.25) for s in g]),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.55, 2, "Step 2: 3 more join. 10 + 3 = 13.")
                + [s for g in G.groups(sl, 10.05, 2.70, 1, 3, d=1.15, dot=0.18,
                                        colour=G.GREEN_BAND) for s in g]),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.50, 3, "Check: 13 - 3 = 10. Yes!")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.60, 12.15,
                                                "13 children are playing.", size=26,
                                                h=0.62)),
        ]

    return G.built(
        prs, "We Do: Teams", "whiteboard", draw,
        [
            "SAY:",
            "- I will do step 1. 2 teams of 5 - equal groups, multiply. 10.",
            "- Your turn: step 2 on your board. Write it... chin it... show me.",
            "- Check it. Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does step 1; students do step 2 and the check.",
            "- After step 2, cold call: Why add? Then: Do you agree? Add one",
            "  thing.",
            "",
            "STEM for the cold call: I know it is add because ...",
            "",
            "CLICK 1 - step 1: 2 x 5 = 10 (teacher).",
            "BEFORE CLICK 2 - boards: step 2.",
            "CLICK 2 - step 2: 10 + 3 = 13.",
            "CLICK 3 - the check.",
            "CLICK 4 - the answer.",
        ])


def we_do_2(prs):
    def draw(sl):
        G.story_card(sl, "20 juice boxes are shared between 4 tables. Each table "
                         "drinks 2. How many are left on each table?")
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "Step 1: share 20 between 4. 20 ÷ 4 = 5 each.")
                + [s for g in G.groups(sl, 7.00, 2.70, 4, 5, d=1.10, dot=0.17,
                                        gap=0.22, colour=ORANGE) for s in g]),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.55, 2, "Step 2: each table drinks 2. 5 - 2 = 3.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.50, 3, "Check: 3 + 2 = 5 on a table. 4 x 5 = 20.")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.60, 12.15,
                                                "3 juice boxes on each table.",
                                                size=26, h=0.62)),
        ]

    return G.built(
        prs, "We Do: Juice Boxes", "whiteboard", draw,
        [
            "SAY:",
            "- Two steps. What is step 1? Turn and tell.",
            "- Do both steps on your board. Write it... chin it... show me.",
            "- Check it. Write it... chin it... show me.",
            "",
            "DO:",
            "- Students do every step; reveal each after the boards are scanned.",
            "- After step 1, cold call: How do you know it is divide? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know step 1 is divide because ...",
            "",
            "CLICK 1 - step 1: 20 shared between 4 is 5 each.",
            "CLICK 2 - step 2: 5 - 2 = 3.",
            "CLICK 3 - the check.",
            "CLICK 4 - the answer.",
            "",
            "TEACHER NOTES:",
            "Fully faded. Watch for 20 - 2 = 18: the question asks about each table.",
        ])


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        parts = W.ppw(sl, 1.20, 3.40, 6.60, 12, 5, 7, hide=None, h=0.50, size=20,
                      a_label="lost", b_label="left")
        made = W.ppw_shapes(parts)
        made.append(textbox(sl, 8.20, 3.30, 4.40, 1.10,
                            ["Step 1: 6 x 2 = 12 socks.", "Step 2: 12 - 5 = 7."],
                            size=20, bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "Socks",
        "6 packs of 2 socks. 5 socks are lost. How many socks are left?",
        ["7", "3", "13", "12"], reveal,
        ("A: 12 socks, then 5 lost. 7 are left.", 4.70),
        "Stopping after step 1",
        "D finds the total, 12, and stops. The question asks how many are LEFT, "
        "so there is a second step: take away the 5 lost socks.",
        3, "I know it is 7 because ...", "A", "Ds")


def reteach_2(prs):
    def draw(sl):
        G.op_chip(sl, 1.30, 2.55, "1", 0.80, fill=ORANGE)
        textbox(sl, 2.30, 2.60, 9.50, 0.70, "6 packs of 2: 6 x 2 = 12 socks.", size=26,
                bold=True, color=BLACK)
        G.op_chip(sl, 1.30, 3.65, "2", 0.80, fill=BLUE)
        textbox(sl, 2.30, 3.70, 9.50, 0.70, "5 are lost: 12 - 5 = 7 socks left.",
                size=26, bold=True, color=BLACK)
        V.answer_banner(sl, 0.95, 5.30, 11.45,
                        "Reread the question after step 1. Is there more to do?",
                        size=24, h=0.70)

    return G.reteach(
        prs, "Is There Another Step?", "Read the question again after step 1.",
        draw,
        ["After step 1, I read the question again. It asks how many are left.",
         "So I am not finished: step 2 takes away the lost socks."],
        ["Give students a step 1 / step 2 strip to write each step on.",
         "Try next on boards: 3 packs of 2 socks, 1 lost. Expect 5."])


# ======================================================================================
# Summarise - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    for g in G.groups(sl, x + 0.40, y, 2, 5, d=0.80, dot=0.13, gap=0.30,
                      colour=BLUE):
        pass


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "3 plates of 5 biscuits. We eat 4.", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Step 1: 3 x 5 = 15.  Step 2: 15 - 4 = 11.",
            size=15, bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Check: 11 + 4 = 15. 11 biscuits.", size=15,
            bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your scrapbook. Start with the green Enabler.",
    "- Core questions have two steps. Write step 1 and step 2, like the worked",
    "  example.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose D in Hinge 2.",
    "- Enabling Scaffold: the groups and step boxes drawn.",
    "- Feedback names the step: You found the total in step 1 - that is why",
    "  step 2 worked.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 10  (b) 6  (c) 15.",
    "Core: (d) 2 x 10 = 20, 20 - 6 = 14  (e) 4 x 5 = 20, 20 + 3 = 23",
    "(f) 12 divided by 2 = 6, 6 + 4 = 10.",
    "Extension: (g) 5 x 4 = 20, 20 divided by 2 = 10 each  (h) 4.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- Stopping after step 1 in (d): ask them to reread the question.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Two Steps",
        "First, find the hidden number.   Next, use it in step 2.   "
        "Then, check your answer.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.85, q_size=16,
                     a_size=15, questions=[
                         ("2 bags of 5. How many?", "10"),
                         ("10 - 4 = ?", "6"),
                         ("5 + 5 + 5 = ?", "15"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[
                      ("2 boxes of 10 pens. 6 are lost. How many left?",
                       "20, then 14"),
                      ("4 x 5 + 3 = ?", "20, then 23"),
                      ("12 ÷ 2 + 4 = ?", "6, then 10"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("5 packs of 4 cards are shared between 2 friends. How many each?",
             "20 cards, 10 each"),
            ("? x 3 + 2 = 14", "4"),
            ("3 packs of 5 stickers. You give away 7. How many left?",
             "15, then 8"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    resource_key=2,
    lesson_label="Lesson 2",
    topic="Worded Problems: Two Steps",
    header_notes=[
        "SAY:",
        "- Last session we chose the operation. Today some stories need two.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 2 of 5. Step 1 finds the hidden number; step 2",
        "uses it. Every step still starts with: what is happening?",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (what is step 1?), Hinge 2 (stopping after",
        "step 1), Exit Ticket.",
    ],
    review_focus="Division: Equal Groups",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Equal groups.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from last week, then a two-item Do Now from Session 1.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Subtraction",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Subtraction"),
    launch_title="Prior Knowledge: What Do We Need First?",
    launch_materials="Counters, cups, whiteboards",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- 3 cups of 4 counters at the front for the I Do.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 2)),
    intention="We are learning to solve worded problems with two steps.",
    criteria=["solve a one-step problem with a picture.",
              "find the hidden number in step 1.",
              "use it in step 2 and check my answer."],
    li_notes=G.li_notes("one step with a picture (Level 1, VC2M1N06)",
                        "finding the hidden number (VC2M2N06)",
                        "two steps checked (VC2M2N05, VC2M2A04)"),
    word_a="Step",
    word_b="Total",
    mini_a=mini_step,
    mini_b=mini_total,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_step,
    vocab_b=vocab_total,
    explore_title="Two-Step Problems",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Two Steps", "Scrapbooks, counters, cups",
                          ["Find the hidden number.", "Use it in step 2.",
                           "Check your answer."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("3 teams of 4 children. 2 go home. How many are left?",
                    "Ali: 2 bags of 6 apples, we eat 3. Ali wrote 6 - 3 = 3. Fix "
                    "his mistake."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=19,
    exit_notes=G.exit_notes(
        "two steps.", "find Ali's mistake and fix it.",
        "(1) 3 x 4 = 12, 12 - 2 = 10. (2) Ali skipped step 1: 2 x 6 = 12 apples,",
        "they work with the teacher at the Session 3 We Do (step strips).",
        "Session 3's Do Now has the same error - sit with them then."),
    reflect_criteria=["I can solve a one-step problem with a picture.",
                      "I can find the hidden number in step 1.",
                      "I can use it in step 2 and check my answer."],
    reflect_question="Turn and talk: how do you know a problem has two steps?",
    reflect_notes=G.reflect_notes("Next session: plan a class party with all four "
                                  "operations."),
)
# The second half of the Ali answer line sits in the notes block above.
SESSION_2["exit_notes"].insert(10, "then 12 - 3 = 9.")
