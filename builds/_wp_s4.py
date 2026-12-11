"""
Session 4 - Choose the Operation: review and application (Year 3/4, Term 4
Week 8).

No new concept. The explicit teaching revisits the moves students wobble on -
the double rename in subtraction, adding the renamed tens after multiplying,
renaming the leftover ten in division - inside two-step problems, and the core
activity asks students to choose which of the week's operations a situation
needs. The week's operations are interleaved only now, after each was taught.

Core: VC2M4N09 / VC2M3N08 - formulate practical additive and multiplicative
problems as number sentences, choose strategies and interpret the answer in
context; VC2M4N06 - written strategies.

Floor: VC2M2N06 - whole-dollar money problems, choosing the operation and
justifying it. Ceiling: VC2M5N09 (simple financial planning), VC2M5N08
(reasonableness), VC2M5N07 (remainders in context).
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
import _frac_vis as V
import _map_vis as M
import _va_vis as VA
import _wp_vis as WP
from _wp_vis import BOX, mini_cols, mini_div, option_row, ring, sentence
from _wp_common import (
    built, do_now, hinge, map_review, organiser, reteach, vocab_card,
    you_do_extension, you_do_parts,
)

PARK_Q = [
    ("Give the grid reference of the BBQ.", M.ref("park", "BBQ"),
     M.ref("park", "BBQ")),
    ("Give the grid reference of the Ducks.", M.ref("park", "Ducks"),
     M.ref("park", "Ducks")),
    ("What is at B1?", M.at("park", "B1"), "B1"),
    ("From the Gate (A4), go 2 east. Where?",
     M.at("park", M.walk("park", "A4", [("E", 2)])) + " (C4)",
     M.walk("park", "A4", [("E", 2)])),
]
M.check([q[1] for q in PARK_Q] == ["D4", "E3", "Sandpit", "Bin (C4)"],
        "Session 4 park map answers changed")


# ======================================================================================
# Daily Review - maps: locate places on a park map using grid references
# ======================================================================================

def daily_review(prs):
    return map_review(
        prs, "park", "Daily Review: Wattle Park Map",
        "Letter across first, then number down. Answer on your whiteboard.",
        PARK_Q,
        [
            "SAY:",
            "- Daily Review. Maps: Wattle Park, a local park.",
            "- To give a grid reference, find the letter above the place, then the",
            "  number beside it. Letter first.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 30 seconds per question, then reveal.",
            "- Number 4: trace the path with your finger, square by square.",
            "",
            "CLICK 1 - the BBQ is at D4.",
            "CLICK 2 - the ducks are at E3.",
            "CLICK 3 - B1 is the sandpit.",
            "CLICK 4 - 2 squares east of the gate is the bin, C4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval: locate objects and landmarks on a map using grid",
            "references (Week 6).",
            "",
            "WATCH FOR:",
            "- Number 4 moving north instead of east. Point to the compass.",
        ],
    )


def do_now_slide(prs):
    return do_now(
        prs, "Divide or Subtract?",
        [
            {"q": "85 stickers shared by 5 kids. How many each?",
             "a": "85 ÷ 5 = 17 each"},
            {"q": "640 seats, 285 full. Lily wrote 640 - 285 = 445. Fix it.",
             "a": "She took small from big. It is 355."},
        ],
        [
            "SAY:",
            "- Do Now. Two problems from Sessions 1 and 3.",
            "- Draw it first. Write it... chin it... show me.",
            "",
            "CLICK 1 - 85 divided by 5 = 17: 8 tens divided by 5 is 1 ten, 3 tens",
            "left, rename as 30 ones; 35 divided by 5 = 7.",
            "CLICK 2 - Lily took the smaller digit from the bigger. Rename: 355.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Sessions 1 and 3. Question 2 is an example with an",
            "error.",
        ],
    )


# ======================================================================================
# Number Fluency - mixed rounding
# ======================================================================================

FLUENCY_FOCUS = "Mixed Rounding"

FLUENCY_MODEL = dict(
    title="I Do: Which Place?",
    icon_name="teacher",
    value=4682, place=100,
    prompt="Round 4682 to the nearest 100. First find the place you round to.",
    steps=[
        "Rounding to hundreds. 4682 is between 4600 and 4700.",
        "Halfway between 4600 and 4700 is 4650.",
        "Look at the tens digit: 8. 8 is 5 or more, so round up.",
        "4682 is closer to 4700.",
    ],
    rule="4682 rounds to 4700",
    note_lines=[
        "SAY:",
        "- This week we rounded to tens, hundreds and thousands. Today they are",
        "  mixed, so read the question carefully.",
        "- Nearest hundred. The hundreds digit is 6: 4682 is between 4600 and",
        "  4700.",
        "- Halfway is 4650. The digit to the right of the hundreds is the tens",
        "  digit, 8. 8 is 5 or more, so round up: 4700.",
        "",
        "THINK ALOUD:",
        "- Which place? Hundreds. Which digit decides? The one just to its right.",
        "",
        "CHECK (mid-model): before click 3 - boards: what if we rounded to the",
        "nearest thousand? Write it... chin it... show me. Expect 5000.",
        "",
        "CLICK 1 - the hundreds digit and the two hundreds either side.",
        "CLICK 2 - halfway, 4650.",
        "CLICK 3 - the tens digit, and the 5-or-more rule.",
        "CLICK 4 - the arrow to the nearer hundred.",
        "CLICK 5 - the answer.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Mixed Rounding",
    items=[(4682, 10), (4682, 1000), (355, 10)],
    note_lines=[
        "SAY:",
        "- Your turn. Read which place each time.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 4680, 5000 and 360.",
        "",
        "CLICK 1 - 4682 to the nearest 10 is 4680.",
        "CLICK 2 - 4682 to the nearest 1000 is 5000.",
        "CLICK 3 - 355 to the nearest 10 is 360. Exactly halfway rounds up.",
        "",
        "WATCH FOR:",
        "- The same number giving different answers. That is right - it depends",
        "  on the place.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Mixed Rounding",
    worked=dict(
        value=2538, place=100, caption="2538 rounds to 2500",
        hints=[
            "First, find the place: hundreds. 2500 and 2600.",
            "Next, the tens digit is 3: round down.",
            "Then, try it: nearest 10 is 2540, 1000 is 3000.",
        ],
    ),
    questions=[
        ("73 to the nearest 10", "70"),
        ("862 to the nearest 100", "900"),
        ("1350 to the nearest 1000", "1000"),
        ("4995 to the nearest 10", "5000"),
        ("6449 to the nearest 100", "6400"),
        ("6449 to the nearest 1000", "6000"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Underline the place first. Then the digit to its right decides.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "5 and 6 round the same number two ways. 6449 to the nearest 1000: the",
        "hundreds digit is 4, so 6000 - the 9 ones do not matter.",
    ],
)


# ======================================================================================
# Launch - which operation?
# ======================================================================================

STORIES = [
    ("Mo has 26 cards. He gets 15 more. How many now?", "+",
     lambda sl, x, y: WP.ppw_shapes(WP.ppw(sl, x, y, 3.30, 41, 26, 15,
                                           hide="whole", h=0.34, size=14))),
    ("26 cards are shared by 2 friends. How many each?", "÷",
     lambda sl, x, y: WP.bar_shapes(WP.group_bar(sl, x, y, 3.30, 2, 13, 26,
                                                 hide="each", h=0.34, size=14))),
    ("Mo buys 2 packs of 26 cards. How many cards?", "×",
     lambda sl, x, y: WP.bar_shapes(WP.group_bar(sl, x, y, 3.30, 2, 26, 52,
                                                 hide="total", h=0.34, size=14))),
    ("Mo has 26 cards. He loses 15. How many are left?", "-",
     lambda sl, x, y: WP.ppw_shapes(WP.ppw(sl, x, y, 3.30, 26, 15, 11, hide="b",
                                           h=0.34, size=14))),
]


def launch(prs):
    def draw(sl):
        steps = []
        for i, (text, op, bar) in enumerate(STORIES):
            x = 0.70 + (i % 2) * 6.10
            y = 2.15 + (i // 2) * 1.95
            V.panel(sl, x, y, 5.90, 1.82)
            textbox(sl, x + 0.15, y + 0.10, 5.60, 0.70, text, size=18, bold=True,
                    color=BLACK)
            steps.append(capture(sl, lambda x=x, y=y, op=op, bar=bar: (
                bar(sl, x + 0.20, y + 0.95)
                + [textbox(sl, x + 4.10, y + 0.80, 1.60, 0.95, op, size=48,
                           bold=True, color=GREEN, align=PP_ALIGN.CENTER)])))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.70, 6.12, 12.00, "Draw it first. The bar tells you the operation.",
            size=20, h=0.62)))
        return steps

    return built(
        prs, "Which Operation?", "whiteboard", draw,
        [
            "SAY:",
            "- Four short stories. All of them have 26 cards.",
            "- For each one, draw the bar in your head, then show me the operation",
            "  on your board: plus, take away, times or divide.",
            "- Story 1. Write it... chin it... show me.",
            "- (Repeat for each story.)",
            "",
            "DO:",
            "- 15 seconds per story. Reveal after the boards are up.",
            "- Cold call after story 2: How do you know it is divide? Then: Do you",
            "  agree? Add one thing.",
            "",
            "CLICK 1 - story 1: the whole is missing, add.",
            "CLICK 2 - story 2: shared equally, divide.",
            "CLICK 3 - story 3: equal groups, total missing, multiply.",
            "CLICK 4 - story 4: a part is missing, subtract.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Interleaving the week's three kinds of problem, now that each has been",
            "taught. Level 2 numbers (VC2M2N06: deciding which operation and",
            "justifying the choice) so every student can join in.",
        ],
        prompt="Same numbers, four stories. Show me the operation.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_operation(sl, cx, top, cw, ch):
    for i, op in enumerate(("+", "-", "×", "÷")):
        x = cx - 1.95 + i * 1.00
        box = WP._rect(sl, x, top + 0.45, 0.85, 0.85, WP.PALE_BLUE, line=BLUE)
        del box
        textbox(sl, x, top + 0.45, 0.85, 0.85, op, size=34, bold=True, color=BLUE,
                align=PP_ALIGN.CENTER, anchor=WP.MSO_ANCHOR.MIDDLE)
    textbox(sl, cx - 2.10, top + 1.60, 4.20, 0.36, "what we do to the numbers",
            size=17, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_two_step(sl, cx, top, cw, ch):
    for i, (label, text) in enumerate((("Step 1", "3 × 25 = 75"),
                                       ("Step 2", "75 - 18 = 57"))):
        y = top + 0.30 + i * 0.75
        WP.step_at(sl, cx - 2.00, y, i + 1, text, w=2.70, size=19)
    textbox(sl, cx - 2.10, top + 1.85, 4.20, 0.36, "the first answer is used again",
            size=16, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Operation. What we do to the numbers: add, subtract, multiply, divide.",
    "- Two-step. A problem with two calculations - the first answer is used",
    "  in the second.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word so the picture sticks.",
    "",
    "TEACHER NOTES:",
    "Choosing operations is the language of VC2M4N09 and VC2M5N09. Two-step",
    "problems pull the whole week together.",
]


def vocab_operation(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.15, 5.00, 0.80,
                ["5 packs of 24 pencils.", "How many pencils?"], size=20,
                color=CHALK)
        sentence(sl, x + 0.20, y + 1.40, 4.90, "5 × 24 = 120", size=32)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.15, 5.00, 0.80,
                ["5 packs of 24 pencils.", "How many pencils?"], size=20,
                color=CHALK)
        sentence(sl, x + 0.20, y + 1.40, 4.90, "24 + 5 = 29", size=32, color=RED)

    return vocab_card(
        prs, "Operation",
        "What we do to the numbers: add, subtract, multiply or divide.",
        ["Packs of 24 are equal groups.", "Equal groups: multiply."],
        ["Adding gives 29 pencils.", "That is barely one pack!"],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Operation. Say it with me.",
            "- The story decides the operation. 5 packs of 24 are equal groups, so",
            "  we multiply.",
            "- Non-example: adding the two numbers gives 29. Does 29 pencils make",
            "  sense for 5 packs? No.",
            "",
            "DO:",
            "- Ask: what would the story need to say for adding to be right? Turn",
            "  and tell, then cold call.",
            "",
            "WATCH FOR:",
            "- Students who choose the operation from a key word alone.",
        ])


def vocab_two_step(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.10, 5.00, 0.70,
                ["3 boxes of 25 balls. 18 are lost.", "How many are left?"],
                size=17, color=CHALK)
        textbox(sl, x + 0.20, y + 0.95, 5.00, 1.20,
                ["1:  3 × 25 = 75", "2:  75 - 18 = 57 left"], size=26, bold=True,
                color=BLUE, space_after=4)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.10, 5.00, 0.70,
                ["3 boxes of 25 balls. 18 are lost.", "How many are left?"],
                size=17, color=CHALK)
        textbox(sl, x + 0.20, y + 0.95, 5.00, 1.20,
                ["1:  3 × 25 = 75", "Answer: 75"], size=26, bold=True, color=RED,
                space_after=4)

    return vocab_card(
        prs, "Two-Step",
        "A problem with two calculations. The first answer is used in the second.",
        ["Step 1 finds the balls.", "Step 2 takes the lost ones away."],
        ["Stopped after step 1.", "75 is not how many are left."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Two-step. Say it with me.",
            "- First find how many balls there were: 75. Then use that answer:",
            "  take away the 18 lost.",
            "- Non-example: this student stopped after step 1. Read the question",
            "  again - it asks how many are LEFT.",
            "",
            "DO:",
            "- Ask: how do you know a problem has two steps? Cold call: I know",
            "  because ...",
            "",
            "WATCH FOR:",
            "- Students who answer the first step and stop.",
        ])


# ======================================================================================
# I Do - two two-step problems
# ======================================================================================

def i_do_1(prs):
    return WP.two_step_slide(
        prs, "I Do: Lost Balls", "teacher",
        "A school buys 4 boxes of 38 balls. 65 balls are lost. How many balls are "
        "left?",
        [
            (lambda sl, x, y: WP.bar_shapes(WP.group_bar(
                sl, x, y, 3.00, 4, 38, 152, hide="total", h=0.38, size=15)),
             lambda sl, x, y: mini_cols(sl, x, y, 38, 4, "×", answer=152,
                                        above={1: "3"}, scale=0.42)),
            (lambda sl, x, y: WP.ppw_shapes(WP.ppw(
                sl, x, y, 3.00, 152, 65, 87, hide="b", h=0.38, size=15,
                a_label="lost", b_label="left")),
             lambda sl, x, y: mini_cols(sl, x, y, 152, 65, "-", answer=87,
                                        above={2: "12", 1: "14", 0: "0"},
                                        strikes=(0, 1),
                                        scale=0.42)),
        ],
        ["Draw step 1: 4 equal boxes of 38. Total missing: multiply.",
         "Solve: 8 × 4 = 32, rename 3 tens. 3 × 4 + 3 = 15 tens. 152 balls.",
         "Draw step 2: 152 is the whole. 65 lost. A part is missing: subtract.",
         "Solve: 152 - 65. Rename twice: 12 - 5 = 7, 14 - 6 = 8. 87.",
         "Check: 4 × 40 = 160, 160 - 70 = 90. 87 is close."],
        "Answer it: 87 balls are left.",
        [
            "SAY:",
            "- Read it with me. A school buys 4 boxes of 38 balls...",
            "- Two things happen, so two steps. First the buying: 4 equal boxes.",
            "- 38 times 4. 8 times 4 is 32: write 2, rename 3 tens. 3 times 4 is",
            "  12 tens, plus 3 is 15 tens. 152 balls.",
            "- Now the losing. 152 is the whole. 65 lost is a part. Subtract.",
            "- 2 take away 5? Rename a ten: 12 take away 5 is 7. 4 take away 6?",
            "  Rename a hundred: 14 take away 6 is 8. 87.",
            "- Check: about 160 take away 70 is 90. 87 is close.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What do I need to know first? How many balls there were.",
            "- Have I answered the question? It asks how many are LEFT.",
            "",
            "CHECK (mid-model): before click 3 - turn and tell: what is the whole",
            "for step 2? Expect 152.",
            "",
            "CLICK 1 - draw step 1: equal groups.",
            "CLICK 2 - solve step 1: multiply.",
            "CLICK 3 - draw step 2: a part missing.",
            "CLICK 4 - solve step 2: subtract, with two renames.",
            "CLICK 5 - the estimate check.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Revisits the two moves most students wobbled on: adding the renamed",
            "tens after multiplying (Session 2) and the double rename (Session 1).",
        ],
    )


def i_do_2(prs):
    return WP.two_step_slide(
        prs, "I Do: Sharing the Bill", "teacher",
        "A family pays $45 for dinner and $33 for a movie. 3 people share the cost "
        "equally. How much does each person pay?",
        [
            (lambda sl, x, y: WP.ppw_shapes(WP.ppw(
                sl, x, y, 3.00, 78, 45, 33, hide="whole", h=0.38, size=15,
                a_label="dinner", b_label="movie")),
             lambda sl, x, y: mini_cols(sl, x, y, 45, 33, "+", answer=78,
                                        scale=0.42)),
            (lambda sl, x, y: WP.bar_shapes(WP.group_bar(
                sl, x, y, 3.00, 3, 26, 78, hide="each", h=0.38, size=15)),
             lambda sl, x, y: mini_div(sl, x - 0.10, y + 0.05, 3, 78, quotient=26,
                                       renames={1: "1"}, size=30,
                                       heads=["T", "O"])),
        ],
        ["Draw step 1: dinner and movie join. The whole is missing: add.",
         "Solve: 45 + 33 = $78 altogether.",
         "Draw step 2: $78 shared by 3 people. Each share is missing: divide.",
         "7 tens ÷ 3 = 2 tens, 1 left: rename as 10 ones. 18 ÷ 3 = 6. $26.",
         "Check with the inverse: 3 × 26 = 78."],
        "Answer it: each person pays $26.",
        [
            "SAY:",
            "- Read it with me. A family pays 45 dollars for dinner...",
            "- Step 1: what did they spend altogether? Dinner and movie join, so",
            "  add. 45 plus 33 is 78 dollars.",
            "- Step 2: 78 dollars shared by 3 people. Sharing: divide.",
            "- 7 tens divided by 3 is 2 tens, 1 ten left. Rename it as 10 ones:",
            "  18 ones. 18 divided by 3 is 6. 26 dollars each.",
            "- Check: 3 times 26 is 78.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Can I share before I know the total? No - so adding comes first.",
            "",
            "CHECK (mid-model): before click 3 - boards: which operation for step 2?",
            "Write it... chin it... show me. Expect divide.",
            "",
            "CLICK 1 - draw step 1: whole missing.",
            "CLICK 2 - solve step 1: add.",
            "CLICK 3 - draw step 2: sharing.",
            "CLICK 4 - solve step 2: divide, rename the leftover ten.",
            "CLICK 5 - the check with the inverse.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Revisits renaming the leftover ten (Session 3). Success criterion 2.",
        ],
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "24 - 19"), ("B", "3 × 24"), ("C", "24 + 19"), ("D", "3 + 24")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=28)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + WP.bar_shapes(WP.group_bar(sl, 0.95, 3.55, 3.10, 3, 24, 72,
                                                 hide="total", h=0.40, size=16))
                    + WP.ppw_shapes(WP.ppw(sl, 4.30, 3.55, 3.10, 72, 19, 53,
                                           hide="b", h=0.40, size=16))),
            capture(sl, lambda: V.answer_banner(sl, 7.70, 3.50, 4.70,
                                                "B first: 3 × 24 = 72", size=22,
                                                h=0.62)
                    + [textbox(sl, 7.70, 4.20, 4.70, 0.80,
                               ["Then 72 - 19 = 53.", "Tom has 53 cards."],
                               size=17, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "What is the first step?",
        "Tom buys 3 packs of 24 cards. He gives away 19. How many does he have now?",
        draw,
        "Starting with the last two numbers",
        "Students who choose A take 19 from one pack of 24. But Tom gives the cards "
        "away from ALL his cards - so first find how many he has: 3 x 24 = 72. "
        "Ask: what must I know before I can take any away?",
        [
            "SAY:",
            "- Tom buys 3 packs of 24 cards. He gives away 19. How many now?",
            "- Which calculation do you do FIRST? Draw it on your board.",
            "- Show me A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option and both bars.",
            "CLICK 2 - both steps and the answer.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I do ... first because ...",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.15, 0.50, 0.50, "1", size=26, bold=True, color=ORANGE)
        WP.group_bar(sl, 1.50, 2.20, 5.00, 5, 6, 30, h=0.50, size=20)
        sentence(sl, 7.00, 2.40, 5.40, "5 × 6 = 30 apples", size=26)
        textbox(sl, 0.95, 3.65, 0.50, 0.50, "2", size=26, bold=True, color=ORANGE)
        WP.ppw(sl, 1.50, 3.70, 5.00, 30, 4, 26, hide="b", h=0.50, size=20,
               a_label="eaten", b_label="left")
        sentence(sl, 7.00, 3.90, 5.40, "30 - 4 = 26 apples", size=26)
        textbox(sl, 0.95, 5.15, 11.40, 0.70,
                "First find all the apples. Then take away the ones eaten.", size=21,
                color=BLACK)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "26 apples are left.", size=26,
                        h=0.66)

    return reteach(
        prs, "One Step at a Time",
        "5 bags of 6 apples. 4 apples are eaten. How many are left?",
        draw,
        [
            "SAY:",
            "- Two things happen. First, 5 bags of 6 apples: 5 times 6 is 30.",
            "- Then 4 are eaten. 30 is the whole now. Take away 4: 26.",
            "- Ask yourself: what do I need to know first?",
            "",
            "DO:",
            "- Students act out step 1 with counters, then step 2.",
            "- Try next: 3 boxes of 10 pencils, 7 lost. Expect 30 - 7 = 23.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return WP.two_step_slide(
        prs, "We Do: Empty Seats", "turntalk",
        "A cinema has 6 rows of 28 seats. 95 people are inside. How many seats are "
        "empty?",
        [
            (lambda sl, x, y: WP.bar_shapes(WP.group_bar(
                sl, x, y, 3.00, 6, 28, 168, hide="total", h=0.38, size=13)),
             lambda sl, x, y: mini_cols(sl, x, y, 28, 6, "×", answer=168,
                                        above={1: "4"}, scale=0.42)),
            (lambda sl, x, y: WP.ppw_shapes(WP.ppw(
                sl, x, y, 3.00, 168, 95, 73, hide="b", h=0.38, size=15,
                a_label="full", b_label="empty")),
             lambda sl, x, y: mini_cols(sl, x, y, 168, 95, "-", answer=73,
                                        above={1: "16", 0: "0"}, strikes=(0, 1),
                                        scale=0.42)),
        ],
        ["I draw step 1: 6 equal rows of 28. Total missing: multiply.",
         "Boards: 28 × 6. 48: rename 4 tens. 12 + 4 = 16 tens. 168 seats.",
         "Boards: draw step 2. 168 is the whole. 95 are full.",
         "Boards: 168 - 95. 8 - 5 = 3. 6 - 9? Rename: 16 - 9 = 7. 73.",
         "Check: 6 × 30 = 180, 180 - 100 = 80. 73 is close."],
        "Answer it: 73 seats are empty.",
        [
            "SAY:",
            "- Read it with me. A cinema has 6 rows of 28 seats...",
            "- I will draw step 1: 6 equal rows of 28.",
            "- Your turn: solve step 1. Write it... chin it... show me.",
            "- Now draw step 2 on your board. What is the whole now?",
            "  Write it... chin it... show me.",
            "- Solve step 2. Write it... chin it... show me.",
            "- Answer it: turn and tell your partner.",
            "",
            "DO:",
            "- After step 2, cold call: How do you know 168 is the whole? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know 168 is the whole because ...",
            "",
            "CLICK 1 - the teacher draws step 1.",
            "BEFORE CLICK 2 - boards: solve 28 x 6.",
            "CLICK 2 - step 1 solved: 168 seats.",
            "BEFORE CLICK 3 - boards: draw step 2.",
            "CLICK 3 - the step 2 bar.",
            "BEFORE CLICK 4 - boards: solve 168 - 95.",
            "CLICK 4 - step 2 solved: 73.",
            "CLICK 5 - the estimate check.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Faded worked example across a two-step problem.",
        ],
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "2856"), ("B", "336"), ("C", "55"), ("D", "286")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=30)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.95, 3.50, 5.20,
                                      "Estimate: 7 × 50 = 350", size=22, h=0.62)
                    + [textbox(sl, 0.95, 4.20, 5.20, 0.80,
                               ["336 is close to 350.",
                                "2856 and 55 are not reasonable."],
                               size=17, bold=True, color=CHALK)]),
            capture(sl, lambda: [s for k in ("frame", "labels", "products") for s in
                                 VA.area_model(sl, 7.40, 3.85, 4.60, 1.20, 40, 8, 7,
                                               size=18)[k]]),
        ]

    return hinge(
        prs, "Which answer is reasonable?",
        "A bus carries 48 kids. How many kids fit on 7 buses? Estimate, then choose.",
        draw,
        "Writing each product side by side",
        "Students who choose A work out 7 x 8 = 56 and 7 x 4 = 28, then write 28 "
        "and 56 next to each other. An estimate of 350 shows 2856 is far too big. "
        "D forgot to add the 5 renamed tens.",
        [
            "SAY:",
            "- A bus carries 48 kids. How many fit on 7 buses?",
            "- Estimate first: 48 is about 50. Then solve and choose.",
            "- Show me A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Ds.",
            "",
            "CLICK 1 - the correct option and the estimate.",
            "CLICK 2 - the area model: 280 + 56 = 336.",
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
            "C added 48 and 7: the wrong operation for equal groups.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        WP.round_line(sl, 1.30, 3.00, 5.00, 48, 10, label_size=18, value_size=20)
        textbox(sl, 7.00, 2.25, 5.40, 1.60,
                ["48 is about 50.", "7 × 50 = 350.", "The answer is near 350."],
                size=24, bold=True, color=BLUE, space_after=6)
        textbox(sl, 0.95, 4.35, 11.40, 1.50,
                ["Round, then multiply in your head. Any answer far from 350 is wrong.",
                 "336 is close. 2856 is far too big. 55 is far too small."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "7 × 48 = 336 - close to 350",
                        size=26, h=0.66)

    return reteach(
        prs, "Estimate to Check",
        "7 buses of 48 kids. Is the answer about 30, about 350, or about 3000?",
        draw,
        [
            "SAY:",
            "- Round 48 to the nearest ten: 50.",
            "- 7 times 50 is 350. So the answer must be near 350.",
            "- Now check each answer: is it near 350?",
            "",
            "DO:",
            "- Students round and estimate on boards first.",
            "- Try next: 6 x 52. Expect about 300; exactly 312.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_money(sl, x, y, w, h):
    WP.ppw(sl, x + 0.02, y, 2.05, 50, 27, 23, hide="b", h=0.20, size=11)
    textbox(sl, x + 2.25, y, w - 2.25, 0.92,
            ["$50. Spend $27.", "Change?", "Part missing:", "subtract."], size=11,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.46, 2.20, 0.26, "$50 - $27 = $23", size=13, bold=True,
            color=BLUE)
    textbox(sl, x, y + 0.70, 2.20, 0.24, "$23 change", size=12, bold=True,
            color=GREEN)


def _ex_choose(sl, x, y, w, h):
    WP.ppw(sl, x + 0.02, y, 2.05, 425, 186, 239, hide="b", h=0.20, size=10)
    textbox(sl, x, y + 0.46, 2.30, 0.26, "425 - 186 = 239", size=13, bold=True,
            color=BLUE)
    textbox(sl, x, y + 0.70, 2.30, 0.24, "239 seats empty", size=12, bold=True,
            color=GREEN)
    mini_cols(sl, x + w - WP.cols_size(0.27)[0] + 0.17, y - 0.04, 425, 186, "-",
              answer=239, above={2: "15", 1: "11", 0: "3"}, strikes=(0, 1),
              scale=0.27)


def _ex_two_step(sl, x, y, w, h):
    textbox(sl, x, y - 0.02, w, 0.26, "2 packs of 24. Eat 9. How many left?",
            size=12, bold=True, color=BLACK)
    WP.group_bar(sl, x + 0.02, y + 0.24, 1.70, 2, 24, 48, h=0.15, size=9)
    WP.ppw(sl, x + 1.90, y + 0.24, 1.70, 48, 9, 39, hide="b", h=0.15, size=9)
    textbox(sl, x, y + 0.62, w, 0.24, "1: 2 × 24 = 48   2: 48 - 9 = 39", size=12,
            bold=True, color=BLUE)


PART = {"ex_h": 1.30, "q_size": 13, "a_size": 14, "a_dy": 0.42, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, draw the bar.", "Next, choose +, -, × or ÷.",
                "Then, solve. Say why."],
         worked=_ex_money,
         questions=[("A ball is $14. A bat is $25. How much for both?",
                     "$14 + $25 = $39"),
                    ("9 kids each give $5. How much in total?", "9 × $5 = $45"),
                    ("$40 is shared by 4 kids. How much each?", "$40 ÷ 4 = $10")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, draw it. Choose the operation.", "Next, write the sentence.",
                "Then, solve and estimate."],
         worked=_ex_choose,
         questions=[("A farm had 352 sheep. It got 179 more. How many now?",
                     "352 + 179 = 531"),
                    ("A pack has 32 pencils. How many in 6 packs?", "6 × 32 = 192"),
                    ("76 kids sit 4 to a table. How many tables?", "76 ÷ 4 = 19")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, find the two steps.", "Next, solve step 1, then step 2.",
                "Then, answer the question asked."],
         worked=_ex_two_step,
         questions=[("Lena has $150. She buys 3 games at $45. How much is left?",
                     "3 × $45 = $135, $15 left"),
                    ("96 kids ride 4 buses equally. 3 teachers ride each bus. "
                     "How many people per bus?", "96 ÷ 4 = 24, 24 + 3 = 27"),
                    ("Write a word problem for 5 × 26. Then solve it.",
                     "Any 5 groups of 26 = 130")], q_size=12),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Choose and Solve", YOU_DO_PARTS,
        top_line="Grid book. Draw it, choose the operation, solve it, answer it.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every problem: draw it, then choose plus, take away, times or",
            "  divide. Be ready to say why.",
            "- Part 3 has two steps - and in (i) you write the story.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 1.",
            "- Print the Enabling Scaffold for anyone who needs the bars drawn.",
            "- Feedback names the step: You found the total before you shared it -",
            "  that is why your second step works.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 39 dollars  (b) 45 dollars  (c) 10 dollars each.",
            "Part 2: (d) 531  (e) 192  (f) 19 tables - the operation changes every",
            "time.",
            "Part 3: (g) 15 dollars left  (h) 27 people per bus  (i) open: any",
            "story of 5 equal groups of 26, answer 130.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (h) students who add the 3 teachers to 96 before dividing. Ask:",
            "  does each bus get 3 teachers, or do all the buses share 3? (Each",
            "  bus gets 3, so share the kids first, then add 3.)",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.60, ["4 tents at $96 each, food $57.",
                                "Is $450 enough?"], size=15, bold=True, color=BLACK)
    textbox(sl, x, y + 0.66, w, 0.30, "Estimate: 4 × 100 + 60 = 460. Close!",
            size=14, bold=True, color=BLUE)
    textbox(sl, x, y + 1.06, w, 1.70,
            ["1: 4 × $100 = $400. Take off 4 × $4 = $16.",
             "    4 × $96 = $384",
             "2: $384 + $57 = $441",
             "3: $450 - $441 = $9 spare",
             "Yes, $450 is enough."], size=15, bold=True, color=CHALK,
            space_after=4)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, estimate the total.",
         "Next, plan the steps in order.",
         "Then, answer and say if it is reasonable."],
        _ex_extension,
        [
            ("27 kids go on an excursion. Tickets are $8 each. The bus costs $189. "
             "What is the total cost?",
             "27 × $8 = $216,  $216 + $189 = $405"),
            ("58 kids go camping. Each tent sleeps 4. How many tents are needed? "
             "Explain the remainder.",
             "58 ÷ 4 = 14 r 2, so 15 tents"),
            ("You have $100. Apples are $6 a box, pears $9 a box. Buy at least 2 "
             "of each. Get as close to $100 as you can.",
             "Best is $99, e.g. 9 apples ($54) + 5 pears ($45)"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- These are planning problems with more than one step.",
            "- (l) has many answers. Show your working and say why yours is",
            "  close to 100 dollars.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 405 dollars. (k) 15 tents - 14 tents leave 2",
            "kids with nowhere to sleep. (l) Open. 100 dollars cannot be reached",
            "exactly (6s and 9s always make a multiple of 3), so 99 dollars is",
            "best: 9 apples and 5 pears, 12 apples and 3 pears, 6 apples and",
            "7 pears, or 3 apples and 9 pears. Accept any plan at or under 100",
            "dollars with working.",
            "Level 5 VC2M5N09 (simple financial planning), VC2M5N07 (remainders),",
            "VC2M5N08 (reasonableness).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (l), students who spend over 100 dollars. Ask: what is the",
            "  budget?",
        ],
        blurb="Level 5: plan a budget",
        worked_heading="Worked example - plan the steps",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Number: Choose the Operation",
    header_notes=[
        "SAY:",
        "- This week we added, subtracted, multiplied and divided in word problems.",
        "- Today we choose - and some problems need two steps.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 8, Session 4 of 4: review and application. No new concept.",
        "The I Do, We Do and hinges revisit the moves students wobbled on, inside",
        "two-step problems. Your Turn mixes all three kinds of problem, with an",
        "open item in Part 3 and a budget plan in the Extension.",
        "",
        "Use the Session 3 exit tickets to group students for Your Turn.",
        "",
        "TIMING (about 57 of 60 min): Review + Do Now 5, Fluency 7, Launch +",
        "Our Week 4, LI/SC + vocab 4, I Do 9, Hinge 3, We Do 6, Hinge 3, Your",
        "Turn 12, Exit + Reflect 4. Short of time: skip the Do Now and the",
        "second I Do, and keep Your Turn to Parts 1 and 2.",
        "",
        "DECISION POINTS: Hinge 1 (which step first), Hinge 2 (is it reasonable),",
        "Exit Ticket.",
    ],
    review_focus="Maps: Wattle Park Grid References",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Maps from Week 6.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of grid references, then a two-item Do Now from",
        "Sessions 1 and 3. About 5 minutes in all.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Which Operation?",
    launch_materials="Whiteboards and markers",
    launch_notes=[
        "SAY:",
        "- For the Launch, whiteboards out.",
        "",
        "DO:",
        "- Students write the operation sign big enough to see from the front.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 4)),
    intention="We are learning to choose the operation for a word problem and to "
              "solve two-step problems.",
    criteria=["draw a bar and choose +, -, × or ÷ for a story.",
              "solve a two-step problem, one step at a time.",
              "estimate to check my answer makes sense."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: real problems do not tell you the operation. You have",
        "  to choose.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is Level 2 (choosing and justifying the operation,",
        "VC2M2N06). Criteria 2 and 3 are the week applied: two steps, then the",
        "estimate habit from the fluency all week.",
    ],
    word_a="Operation",
    word_b="Two-step",
    mini_a=mini_operation,
    mini_b=mini_two_step,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_operation,
    vocab_b=vocab_two_step,
    explore_title="Choose the Operation",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) for students who need the",
        "  bars drawn. The Extension is optional paper for early finishers.",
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
    exit_questions=("5 shelves hold 34 books each. 68 books are sold. How many "
                    "are left?",
                    "Write a story for 84 ÷ 4 = □. What does your answer mean?"),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1 has two steps. Question 2: you write the story.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 5 x 34 = 170, 170 - 68 = 102 books. Question 2 is open: any",
        "sharing or grouping story; 84 divided by 4 = 21, and the student says",
        "what the 21 counts (e.g. 21 cards each).",
        "",
        "SORT THE BOARDS for next week:",
        "- Question 1 stopped at 170: two-step problems need more practice.",
        "- Question 2 story does not match division: revisit share or group.",
    ],
    reflect_criteria=["I can choose the operation for a story.",
                      "I can solve a two-step problem.",
                      "I can estimate to check my answer makes sense."],
    reflect_question="Turn and talk: how do you choose the operation? What will you "
                     "do first next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how do you choose the operation? What",
        "  will you do first next time you see a word problem?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: draw it first - the bar shows whether the whole, a part,",
        "the groups or the size of each group is missing.",
    ],
)
