"""
Session 3 - Share or Group? Divide (Year 3/4, Term 4 Week 8).

Core: VC2M3N08 - "modelling and solving practical division problems involving
unknown numbers of groups or finding how much is in each group by representing
the problem with both division and multiplication number sentences" and the
horses-into-paddocks elaboration; VC2M4N06 - written strategies for division
with no remainder (the division bracket, renaming tens as ones); VC2M4A02 -
related division facts.

Floor: VC2M2N05 / VC2M2A03 - sharing into equal groups and groups of, twos
facts, the $36 Think Board elaboration ("explaining whether the answer 9 refers
to people or dollars"). Ceiling: VC2M5N07 - interpreting a remainder in
context (round up for vans); VC2M5A01 / A02 - the inverse to prove a division.

This is the hardest move of the week, so it comes after two sessions of the
same bar. Hinge 1 checks what the answer means; Hinge 2 checks the rename.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, textbox
import _frac_vis as V
import _map_vis as M
import _va_vis as VA
import _wp_vis as WP
from _wp_vis import BOX, mini_div, option_row, ring, sentence
from _wp_common import (
    built, do_now, hinge, map_review, organiser, reteach, vocab_card,
    you_do_extension, you_do_parts,
)

# Daily Review answers come from the shared map data, so they cannot drift.
SHOW_Q = [
    ("What is at C2?", M.at("show", "C2"), "C2"),
    ("What is at E5?", M.at("show", "E5"), "E5"),
    ("Give the grid reference of the Horse ring.", M.ref("show", "Horse ring"),
     M.ref("show", "Horse ring")),
    ("Give the grid reference of First aid.", M.ref("show", "First aid"),
     M.ref("show", "First aid")),
]
M.check([q[1] for q in SHOW_Q] == ["Ice cream", "Pizza", "B3", "D2"],
        "Session 3 show map answers changed")


# ======================================================================================
# Daily Review - maps: read a grid reference map of the showgrounds
# ======================================================================================

def daily_review(prs):
    return map_review(
        prs, "show", "Daily Review: Show Day Map",
        "Letter across first, then number down. Answer on your whiteboard.",
        SHOW_Q,
        [
            "SAY:",
            "- Daily Review. Maps from Week 6. This is the showgrounds.",
            "- A grid reference is a letter and a number. Letter across the top",
            "  first, then the number down the side.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 30 seconds per question, then reveal.",
            "- For numbers 1 and 2, trace along the letter, then down to the number.",
            "",
            "CLICK 1 - C2 is the ice cream stand.",
            "CLICK 2 - E5 is the pizza stand.",
            "CLICK 3 - the horse ring is at B3.",
            "CLICK 4 - first aid is at D2.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval: interpret a grid reference map of a familiar place",
            "(a showgrounds is the brief's own example).",
            "",
            "WATCH FOR:",
            "- 3B instead of B3. Letter first, every time: along the corridor, then",
            "  up the stairs.",
        ],
    )


def do_now_slide(prs):
    return do_now(
        prs, "Add, Subtract or Multiply?",
        [
            {"q": "A tank holds 350 L. 186 L is used. How much is left?",
             "a": "350 - 186 = 164 L"},
            {"q": "Find the mistake: 4 packs of 26. Jay wrote 26 × 4 = 84.",
             "a": "Forgot the 2 renamed tens: 104"},
        ],
        [
            "SAY:",
            "- Do Now. Two problems from Sessions 1 and 2.",
            "- Draw it first. Write it... chin it... show me.",
            "",
            "CLICK 1 - a part is missing: 350 - 186 = 164 L, two renames.",
            "CLICK 2 - 6 x 4 = 24: write 4, rename 2 tens. 2 x 4 = 8 tens, plus 2",
            "is 10 tens. 104, not 84.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Sessions 1 and 2. Question 2 is an example with",
            "an error.",
        ],
    )


# ======================================================================================
# Number Fluency - rounding to the nearest 1000
# ======================================================================================

FLUENCY_FOCUS = "Rounding to the Nearest 1000"

FLUENCY_MODEL = dict(
    title="I Do: Round to the Nearest 1000",
    icon_name="teacher",
    value=3650, place=1000,
    prompt="Round 3650 to the nearest 1000. Which thousand is it closer to?",
    steps=[
        "Rounding to thousands. 3650 is between 3000 and 4000.",
        "Halfway between 3000 and 4000 is 3500.",
        "Look at the hundreds digit: 6. 6 is 5 or more, so round up.",
        "3650 is closer to 4000.",
    ],
    rule="3650 rounds to 4000",
    note_lines=[
        "SAY:",
        "- Watch me round 3650 to the nearest thousand.",
        "- The thousands digit is 3, so 3650 is between 3000 and 4000.",
        "- Halfway is 3500.",
        "- The digit to the right of the thousands is the hundreds digit, 6.",
        "  6 is 5 or more, so 3650 rounds up to 4000.",
        "",
        "THINK ALOUD:",
        "- Same rule, bigger place. The digit just to the right decides.",
        "",
        "CHECK (mid-model): before click 3 - boards: which digit decides?",
        "Write it... chin it... show me. Expect the hundreds digit, 6.",
        "",
        "CLICK 1 - the thousands digit and the two thousands either side.",
        "CLICK 2 - halfway, 3500.",
        "CLICK 3 - the hundreds digit, and the 5-or-more rule.",
        "CLICK 4 - the arrow to the nearer thousand.",
        "CLICK 5 - the answer.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Round to the Nearest 1000",
    items=[(2380, 1000), (5700, 1000), (7499, 1000)],
    note_lines=[
        "SAY:",
        "- Your turn. Round each number to the nearest thousand.",
        "- Find the thousands either side, then look at the hundreds digit.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 2000, 6000 and 7000.",
        "",
        "CLICK 1 - 2380 rounds to 2000.",
        "CLICK 2 - 5700 rounds to 6000.",
        "CLICK 3 - 7499 rounds to 7000. Only the hundreds digit, 4, decides.",
        "",
        "WATCH FOR:",
        "- 7499 rounded to 8000 because of the 9s. Point to the hundreds digit.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Nearest 1000",
    worked=dict(
        value=4318, place=1000, caption="4318 rounds to 4000",
        hints=[
            "First, find the thousands either side: 4000 and 5000.",
            "Next, look at the hundreds digit: 3.",
            "Then, 4 or less rounds down: 4000.",
        ],
    ),
    questions=[
        ("1800 to the nearest 1000", "2000"),
        ("6200 to the nearest 1000", "6000"),
        ("2500 to the nearest 1000", "3000"),
        ("8740 to the nearest 1000", "9000"),
        ("5099 to the nearest 1000", "5000"),
        ("9612 to the nearest 1000", "10 000"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- The hundreds digit decides.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "5099: the 9s are a trap - the hundreds digit is 0, so round down.",
        "9612 crosses into ten thousands: between 9000 and 10 000.",
    ],
)


# ======================================================================================
# Launch - 12 counters, two ways
# ======================================================================================

def launch(prs):
    def draw(sl):
        textbox(sl, 0.80, 2.15, 5.70, 0.50, "Share 12 into 3 equal groups.", size=21,
                bold=True, color=BLACK)
        textbox(sl, 6.95, 2.15, 5.70, 0.50, "Put 12 into groups of 3.", size=21,
                bold=True, color=BLACK)
        share = WP.circles(sl, 1.00, 2.85, 3, 4, d=1.35, dot=0.26, gap=0.35,
                           per_row=2)
        group = WP.circles(sl, 7.00, 2.85, 4, 3, d=1.18, dot=0.26, gap=0.22,
                           per_row=3)
        return [
            [s for g in share for s in g],
            capture(sl, lambda: [sentence(sl, 1.00, 4.45, 5.40, "12 ÷ 3 = 4", size=30),
                                 textbox(sl, 1.00, 5.05, 5.40, 0.42,
                                         "The 4 means: 4 in each group.", size=18,
                                         bold=True, color=GREEN)]),
            [s for g in group for s in g],
            capture(sl, lambda: [sentence(sl, 7.00, 4.45, 5.40, "12 ÷ 3 = 4", size=30),
                                 textbox(sl, 7.00, 5.05, 5.40, 0.42,
                                         "The 4 means: 4 groups.", size=18,
                                         bold=True, color=GREEN)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.80, 6.05, 11.90,
                "Same sentence, different story. Say what the answer means.",
                size=20, h=0.66)),
        ]

    return built(
        prs, "Share or Group?", "materials", draw,
        [
            "SAY:",
            "- 12 counters. First I share them into 3 equal groups. Deal them out",
            "  with me: one, two, three... 4 in each group.",
            "- Now 12 counters again, but this time I make groups of 3. How many",
            "  groups? 4 groups.",
            "- Both are 12 divided by 3 equals 4. But the 4 means something",
            "  different.",
            "- Turn and tell: what does the 4 mean in each story?",
            "",
            "DO:",
            "- Pairs act out both with 12 counters as the slide builds.",
            "- Cold call two pairs. Expect: 4 in each group; 4 groups.",
            "",
            "CLICK 1 - sharing into 3 groups.",
            "CLICK 2 - 12 divided by 3 = 4: four in each group.",
            "CLICK 3 - making groups of 3.",
            "CLICK 4 - 12 divided by 3 = 4: four groups.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "The VC2M2N05 elaboration: the difference between dividing a set into",
            "3 equal groups and into groups of 3. The VC2M2N06 elaborations name",
            "Yangamini, a Tiwi children's game of equal grouping and sharing. A",
            "local example from a respected source (ask your Koorie Engagement",
            "Support Officer) can open the lesson - never invent one.",
        ],
        prompt="12 counters, two ways. What does the answer mean?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_share(sl, cx, top, cw, ch):
    WP.circles(sl, cx - 1.75, top + 0.30, 3, 4, d=1.05, dot=0.20, gap=0.30,
               per_row=2)
    textbox(sl, cx - 2.10, top + 1.55, 4.20, 0.36, "12 shared by 3 = 4 each",
            size=18, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_inverse(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.10, top + 0.30, 4.20, 0.56, "3 × 4 = 12", size=30, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 0.92, 4.20, 0.56, "12 ÷ 3 = 4", size=30, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 1.60, 4.20, 0.36, "undo each other", size=17,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Share. Split a total into equal groups so each gets the same.",
    "- Inverse. The opposite operation - multiplying undoes dividing.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word so the picture sticks.",
    "",
    "TEACHER NOTES:",
    "Share comes from the VC2M2N05 / VC2M3N08 elaborations. Inverse is used in",
    "the Level 3 elaborations (the inverse relationship) and is how we check",
    "every division today.",
]


def vocab_share(prs):
    def example(sl, x, y, w, h):
        WP.circles(sl, x + 0.35, y + 0.20, 4, 2, d=1.05, dot=0.24, gap=0.18,
                   per_row=2)
        sentence(sl, x + 0.35, y + 1.75, 4.80, "8 ÷ 4 = 2 each", size=30)

    def nonexample(sl, x, y, w, h):
        for i, per in enumerate((3, 1, 2, 2)):
            WP.circles(sl, x + 0.35 + i * 1.23, y + 0.20, 1, per, d=1.05, dot=0.24,
                       gap=0.18, per_row=2)
        sentence(sl, x + 0.35, y + 1.75, 4.80, "Not fair: 3, 1, 2, 2", size=26,
                 color=RED)

    return vocab_card(
        prs, "Share",
        "Split a total into equal groups so every group gets the same amount.",
        ["8 shared by 4 people:", "2 each. Fair."],
        ["Some got more than others.", "That is not sharing equally."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Share. Say it with me.",
            "- 8 counters shared by 4 people. Everyone gets 2. Equal shares.",
            "- Non-example: 3, 1, 2 and 2. All 8 were handed out, but it is not",
            "  equal, so it is not dividing.",
            "",
            "DO:",
            "- Ask: how would you fix the non-example? Turn and tell, cold call.",
            "",
            "WATCH FOR:",
            "- Students who think sharing just means giving everything out.",
        ])


def vocab_inverse(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.15, 5.00, 0.50, "72 ÷ 4 = 18", size=28,
                bold=True, color=BLACK)
        textbox(sl, x + 0.20, y + 0.80, 5.00, 0.50, "Check: 4 × 18 = 72", size=28,
                bold=True, color=GREEN)
        textbox(sl, x + 0.20, y + 1.55, 5.00, 0.80,
                ["Multiplying gets back to 72.", "The answer is right."], size=18,
                color=CHALK)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.15, 5.00, 0.50, "72 ÷ 4 = 17", size=28,
                bold=True, color=BLACK)
        textbox(sl, x + 0.20, y + 0.80, 5.00, 0.50, "Check: 4 × 17 = 68", size=28,
                bold=True, color=RED)
        textbox(sl, x + 0.20, y + 1.55, 5.00, 0.80,
                ["68 is not 72.", "The division was wrong."], size=18, color=CHALK)

    return vocab_card(
        prs, "Inverse",
        "The opposite operation. Multiplying undoes dividing, so we use it to check.",
        ["4 × 18 gets back to 72.", "So 72 ÷ 4 = 18 is right."],
        ["4 × 17 = 68, not 72.", "The check caught the mistake."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Inverse. Say it with me.",
            "- Multiplying and dividing undo each other. If 72 divided by 4 is 18,",
            "  then 4 times 18 must be 72.",
            "- Non-example: 4 times 17 is only 68. The check tells us 17 is wrong.",
            "",
            "DO:",
            "- Ask: what is the inverse of adding? Cold call: I know because ...",
            "",
            "WATCH FOR:",
            "- Students who check by dividing again. The check uses the opposite.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

DIV_HEADS = ["T", "O"]


def i_do_1(prs):
    return WP.problem_slide(
        prs, "I Do: Horses in Paddocks", "teacher",
        "A farmer shares 72 horses equally into 4 paddocks. How many horses are in "
        "each paddock?",
        lambda sl: WP.bar_shapes(WP.group_bar(sl, 0.75, 2.42, 5.20, 4, 18, 72,
                                              hide="each", h=0.46, size=20,
                                              each_label="4 paddocks, the same in each")),
        "72 ÷ 4 = %s   and   4 × %s = 72" % (BOX, BOX),
        dict(kind="div", divisor=4, dividend=72, heads=DIV_HEADS),
        [
            {"q": (0, "1"), "rn": (1, "3"), "flag": "3 tens = 30 ones",
             "text": "Solve it. Tens: 7 tens ÷ 4 = 1 ten each, 3 tens left. "
                     "Rename them as 30 ones."},
            {"q": (1, "8"), "text": "Ones: 30 + 2 = 32 ones. 32 ÷ 4 = 8 each."},
            {"text": "Check with the inverse: 4 × 18 = 72. It works."},
        ],
        "Answer it: 18 horses are in each paddock.",
        [
            "SAY:",
            "- Read it with me. A farmer shares 72 horses...",
            "- Draw it. 72 is the whole. It is shared into 4 equal paddocks. How",
            "  many in each is missing.",
            "- Write it. 72 divided by 4 equals box. Or: 4 times box equals 72.",
            "- Solve it. Start with the biggest place. 7 tens shared by 4: 1 ten",
            "  each, and 3 tens left over.",
            "- 3 tens can't be shared as tens, so rename them: 30 ones. 30 and 2 is",
            "  32 ones.",
            "- 32 ones shared by 4 is 8 each. 18.",
            "- Check with the inverse: 4 times 18 is 72.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is the number of groups or the size of each group missing? The size",
            "  of each paddock. That is sharing.",
            "- Division starts at the LEFT, the biggest place - not the ones.",
            "",
            "CHECK (mid-model): before click 4 - boards: 3 tens and 2 ones. How",
            "many ones is that? Write it... chin it... show me. Expect 32.",
            "",
            "CLICK 1 - draw it: 4 equal groups, each one missing.",
            "CLICK 2 - write it: both number sentences and the bracket.",
            "CLICK 3 - the tens, rename 3 tens as 30 ones.",
            "CLICK 4 - the ones.",
            "CLICK 5 - the check with the inverse.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "The VC2M3N08 horses-into-paddocks elaboration. Say division bracket,",
            "not bus stop. Say rename, not carry. Success criterion 2.",
        ],
        sentence_size=20,
    )


def i_do_2(prs):
    return WP.problem_slide(
        prs, "I Do: Teams of 6", "teacher",
        "84 students make teams of 6. How many teams are there?",
        lambda sl: WP.bar_shapes(WP.groups_unknown(sl, 0.75, 2.42, 5.20, 84, 6,
                                                   shown=3, h=0.46, size=16,
                                                   each_label="teams of 6")),
        "84 ÷ 6 = %s   and   %s × 6 = 84" % (BOX, BOX),
        dict(kind="div", divisor=6, dividend=84, heads=DIV_HEADS),
        [
            {"q": (0, "1"), "rn": (1, "2"), "flag": "2 tens = 20 ones",
             "text": "Tens: 8 tens ÷ 6 = 1 ten, 2 tens left. Rename them as 20 ones."},
            {"q": (1, "4"), "text": "Ones: 20 + 4 = 24 ones. 24 ÷ 6 = 4."},
            {"text": "Check with the inverse: 14 × 6 = 84."},
        ],
        "Answer it: there are 14 teams.",
        [
            "SAY:",
            "- Read it with me. 84 students make teams of 6.",
            "- Draw it. 84 is the whole. Each group is 6. This time the number of",
            "  groups is missing.",
            "- Write it. 84 divided by 6 equals box, and box times 6 equals 84.",
            "- Tens: 8 tens in groups of 6 - 1 ten, 2 tens left. Rename: 20 ones.",
            "- Ones: 24 ones in sixes is 4. 14.",
            "- Check: 14 times 6 is 84. The answer is 14 teams - not 14 students.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What does my answer count? Teams. So the sentence says teams.",
            "",
            "CHECK (mid-model): before click 6 - turn and tell: 14 what? Expect",
            "14 teams.",
            "",
            "CLICK 1 - draw it: groups of 6, how many groups missing.",
            "CLICK 2 - write it: both number sentences and the bracket.",
            "CLICK 3 - the tens, rename 2 tens as 20 ones.",
            "CLICK 4 - the ones.",
            "CLICK 5 - the check with the inverse.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Grouping (unknown number of groups). Same calculation as sharing - the",
            "difference is what the answer means. Success criterion 2.",
        ],
        sentence_size=20,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "how many bags"), ("B", "apples in each bag"),
               ("C", "apples left over"), ("D", "how many apples")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=19)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + WP.bar_shapes(WP.group_bar(sl, 0.95, 3.55, 6.00, 3, 32, 96,
                                                 h=0.46, size=20,
                                                 each_label="3 bags, 32 in each"))),
            capture(sl, lambda: V.answer_banner(sl, 7.40, 3.50, 5.00,
                                                "96 ÷ 3 = 32", size=26, h=0.62)
                    + [textbox(sl, 7.40, 4.22, 5.00, 0.80,
                               ["We knew the bags: 3.", "32 is the apples in each bag."],
                               size=17, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "What does the answer mean?",
        "96 apples are shared equally into 3 bags. 96 ÷ 3 = 32. What is the 32?",
        draw,
        "The answer is the groups",
        "Students who choose A think the answer to a division is always how many "
        "groups. Here the 3 bags were given - the missing part was the size of each "
        "group. Draw the bar and point at the box before you answer.",
        [
            "SAY:",
            "- 96 apples shared equally into 3 bags. 96 divided by 3 is 32.",
            "- What does the 32 tell us? Draw the bar on your board, then choose.",
            "- Show me A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option and the bar.",
            "CLICK 2 - the number sentence and what it means.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know 32 is ... because the ... was given.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        WP.circles(sl, 0.95, 2.35, 4, 8, d=1.30, dot=0.26, gap=0.25, per_row=3)
        textbox(sl, 0.95, 3.85, 6.40, 0.40, "Deal $1 at a time to each person.",
                size=17, bold=True, color=CHALK)
        textbox(sl, 7.80, 2.35, 4.80, 1.80,
                ["32 ÷ 4 = 8", "4 × 8 = 32"], size=32, bold=True, color=BLUE,
                space_after=6)
        textbox(sl, 0.95, 4.45, 11.40, 1.40,
                ["We knew the people: 4. The missing part is each share.",
                 "So the 8 is dollars each - not 8 people."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "Each person gets $8.", size=26,
                        h=0.66)

    return reteach(
        prs, "Share and Say What It Means",
        "A prize of $32 is shared between 4 people. How much does each get?",
        draw,
        [
            "SAY:",
            "- $32 shared between 4 people. Deal it out: one dollar each, again",
            "  and again, until it is all gone.",
            "- Each person has 8. So 32 divided by 4 is 8, and 4 times 8 is 32.",
            "- Does 8 mean people or dollars? We knew the people. So 8 dollars each.",
            "",
            "DO:",
            "- Students deal 32 counters into 4 groups.",
            "- Try next: 20 stickers, 5 each. How many children? Expect 4 children.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return WP.problem_slide(
        prs, "We Do: Bags of Rolls", "turntalk",
        "A baker has 78 rolls. She packs 6 rolls in each bag. How many bags does "
        "she fill?",
        lambda sl: WP.bar_shapes(WP.groups_unknown(sl, 0.75, 2.42, 5.20, 78, 6,
                                                   shown=3, h=0.46, size=16,
                                                   each_label="bags of 6")),
        "78 ÷ 6 = %s   and   %s × 6 = 78" % (BOX, BOX),
        dict(kind="div", divisor=6, dividend=78, heads=DIV_HEADS),
        [
            {"q": (0, "1"), "rn": (1, "1"), "flag": "1 ten = 10 ones",
             "text": "Boards: the tens. 7 tens ÷ 6 = 1 ten, 1 ten left. Rename it."},
            {"q": (1, "3"), "text": "Boards: the ones. 18 ones ÷ 6 = 3."},
            {"text": "Check with the inverse: 13 × 6 = 78."},
        ],
        "Answer it: she fills 13 bags.",
        [
            "SAY:",
            "- Read it with me. A baker has 78 rolls...",
            "- I will draw it. 78 is the whole, cut into bags of 6. The number of",
            "  bags is missing.",
            "- Your turn: write both number sentences. Write it... chin it...",
            "  show me.",
            "- Now the tens. Write it... chin it... show me.",
            "- Now the ones. Write it... chin it... show me.",
            "- Check with the inverse, then answer it: turn and tell.",
            "",
            "DO:",
            "- After the tens, cold call: How do you know there is 1 ten left? Then:",
            "  Do you agree? Add one thing.",
            "",
            "STEM for the cold call: I know there is 1 ten left because ...",
            "",
            "CLICK 1 - the teacher draws the bar.",
            "BEFORE CLICK 2 - boards: both number sentences.",
            "CLICK 2 - the number sentences and the bracket.",
            "BEFORE CLICK 3 - boards: the tens.",
            "CLICK 3 - the tens, rename 1 ten.",
            "BEFORE CLICK 4 - boards: the ones.",
            "CLICK 4 - the ones.",
            "CLICK 5 - the check with the inverse.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Faded worked example. Boards showing 11 r 2 shared the tens, then",
            "left the leftover ten behind - re-teach 2 uses MAB for exactly that.",
        ],
        sentence_size=20,
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "29"), ("B", "22 r 1"), ("C", "90"), ("D", "28")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=30)
        return [
            capture(sl, lambda: [ring(sl, centres[0][0], centres[0][1], 3.00, 1.22)]
                    + mini_div(sl, 1.30, 3.55, 3, 87, quotient=29, renames={1: "2"},
                               size=34, heads=DIV_HEADS)),
            capture(sl, lambda: V.answer_banner(sl, 5.20, 3.60, 7.20,
                                                "A: 29 stickers each", size=24, h=0.62)
                    + [textbox(sl, 5.20, 4.32, 7.20, 0.90,
                               ["8 tens ÷ 3 = 2 tens, 2 tens left: rename as 20 ones.",
                                "27 ones ÷ 3 = 9.  Check: 3 × 29 = 87."],
                               size=17, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "87 ÷ 3 = ?",
        "87 stickers are shared equally between 3 friends. How many does each get?",
        draw,
        "Not renaming the leftover tens",
        "Students who choose B share the tens (2 each, 2 left), then share only the "
        "7 ones (2 each, 1 left) and leave the 2 tens behind. Leftover tens must be "
        "renamed as ones and shared too: 20 + 7 = 27 ones.",
        [
            "SAY:",
            "- 87 stickers shared equally between 3 friends. How many each?",
            "- Use the division bracket on your board, then choose.",
            "- Show me A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct option and the bracket with the rename.",
            "CLICK 2 - the steps and the check.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose A - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose A: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "C added the numbers. D is near the answer but fails the inverse",
            "check: 3 x 28 = 84.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        VA.mab(sl, 0.95, 2.35, 0, 5, 6, unit=1.20)
        textbox(sl, 0.95, 3.75, 4.50, 0.40, "56 = 5 tens and 6 ones", size=17,
                bold=True, color=CHALK)
        mini_div(sl, 9.30, 2.15, 4, 56, quotient=14, renames={1: "1"}, size=40,
                 heads=DIV_HEADS)
        textbox(sl, 0.95, 4.35, 11.40, 1.60,
                ["5 tens shared by 4: 1 ten each, 1 ten left over.",
                 "Swap the leftover ten for 10 ones: 10 + 6 = 16 ones.",
                 "16 ones shared by 4: 4 each. So each gets 1 ten and 4 ones: 14."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "56 ÷ 4 = 14", size=26, h=0.66)

    return reteach(
        prs, "Rename the Leftover Ten",
        "56 marbles are shared by 4 friends. How many does each get?",
        draw,
        [
            "SAY:",
            "- 56 is 5 tens and 6 ones. Share the tens first: 1 ten each, and",
            "  1 ten left over.",
            "- We cannot split a ten rod 4 ways, so we swap it for 10 ones.",
            "- Now 16 ones. Shared by 4 is 4 each. Each friend has 1 ten and",
            "  4 ones: 14.",
            "",
            "DO:",
            "- Students share real MAB: trade the leftover rod for 10 cubes.",
            "- Try next: 65 divided by 5. Expect 13.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_share(sl, x, y, w, h):
    WP.circles(sl, x + 0.05, y + 0.02, 2, 4, d=0.62, dot=0.15, gap=0.12, per_row=2)
    textbox(sl, x + 1.55, y, w - 1.55, 0.66,
            ["8 shared by 2.", "8 ÷ 2 = 4 each", "2 × 4 = 8"], size=12, bold=True,
            color=CHALK)
    textbox(sl, x, y + 0.68, 1.50, 0.26, "Each gets 4.", size=13, bold=True,
            color=GREEN)


def _example(bar_fn, sentence_text, answer_text, divisor, dividend, quotient,
             renames):
    def draw(sl, x, y, w, h):
        bar_fn(sl, x, y)
        textbox(sl, x, y + 0.48, 2.30, 0.22, sentence_text, size=13, bold=True,
                color=BLUE)
        textbox(sl, x, y + 0.67, 2.30, 0.22, answer_text, size=12, bold=True,
                color=GREEN)
        mini_div(sl, x + w - WP.mini_div_w(dividend, 24) - 0.05, y + 0.02, divisor,
                 dividend, quotient=quotient, renames=renames, size=24)
    return draw


PART = {"ex_h": 1.30, "q_size": 13, "a_size": 14, "a_dy": 0.42, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, draw circles or groups.", "Next, share or group them.",
                "Then, write ÷ and ×."],
         worked=_ex_share,
         questions=[("18 socks are shared by 2 kids. How many each?",
                     "18 ÷ 2 = 9"),
                    ("20 cards go in groups of 5. How many groups?", "20 ÷ 5 = 4"),
                    ("$36 is shared by 4 people. How much each?",
                     "36 ÷ 4 = 9, $9 each")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, draw the shared bar.", "Next, divide: tens first.",
                "Then, rename leftover tens."],
         worked=_example(lambda sl, x, y: WP.group_bar(sl, x + 0.02, y + 0.02, 2.05,
                                                       4, 13, 52, hide="each",
                                                       h=0.20, size=10),
                         "52 ÷ 4 = 13", "13 each", 4, 52, 13, {1: "1"}),
         questions=[("64 pencils are shared into 4 tubs. How many in each?",
                     "64 ÷ 4 = 16"),
                    ("75 kids make 5 equal teams. How many in each team?",
                     "75 ÷ 5 = 15"),
                    ("96 eggs are shared onto 8 trays. How many on each?",
                     "96 ÷ 8 = 12")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, draw groups of the size.", "Next, divide in the bracket.",
                "Then, check with ×."],
         worked=_example(lambda sl, x, y: WP.groups_unknown(sl, x + 0.02, y + 0.02,
                                                            2.05, 54, 3, shown=3,
                                                            h=0.20, size=9),
                         "54 ÷ 3 = 18", "18 × 3 = 54", 3, 54, 18, {1: "2"}),
         questions=[("84 chairs are put in rows of 7. How many rows?",
                     "84 ÷ 7 = 12, 12 × 7 = 84"),
                    ("72 L of water fills 3 L buckets. How many buckets?",
                     "72 ÷ 3 = 24, 24 × 3 = 72"),
                    ("90c is made of 5c coins. How many coins?",
                     "90 ÷ 5 = 18, 18 × 5 = 90")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Share or Group", YOU_DO_PARTS,
        top_line="Grid book. For each one: draw it, write ÷ and ×, solve it, "
                 "answer it.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Draw it first. Then write the divide sentence and the times",
            "  sentence.",
            "- In the bracket, start with the tens. Rename any tens left over.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose B in Hinge 2.",
            "- Counters and MAB on the tables.",
            "- Print the Enabling Scaffold for anyone who needs the groups drawn.",
            "- Feedback names the step: You renamed the leftover ten as ones - that",
            "  is why your answer checks.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 9  (b) 4  (c) 9 dollars each.",
            "Part 2: (d) 16  (e) 15  (f) 12 - every one renames tens.",
            "Part 3: (g) 12 rows  (h) 24 buckets  (i) 18 coins.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (f) 96 divided by 8: students who write 10 r 6 forgot the leftover",
            "  ten. 9 tens divided by 8 is 1 ten, 1 ten left, so 16 ones.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.60, ["53 children. Each car holds 4.",
                                "How many cars are needed?"], size=15, bold=True,
            color=BLACK)
    mini_div(sl, x + 0.10, y + 0.78, 4, 53, quotient=13, renames={1: "1"}, size=30,
             heads=DIV_HEADS, rem=1)
    textbox(sl, x + 3.05, y + 0.80, w - 3.05, 1.95,
            ["13 cars hold 52.", "1 child is left.", "That child needs",
             "a car too:", "14 cars."], size=15, bold=True, color=BLUE)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, divide. Write any remainder.",
         "Next, ask: what does the remainder mean?",
         "Then, round up, round down, or say what is left."],
        _ex_extension,
        [
            ("95 stickers shared by 4 kids. How many does each get? How many "
             "are left?",
             "95 ÷ 4 = 23 r 3: 23 each, 3 left over"),
            ("87 people go to the zoo. A van holds 6. How many vans are needed?",
             "87 ÷ 6 = 14 r 3, so 15 vans"),
            ("A baker has 75 eggs. A box holds 6. How many full boxes can she "
             "fill?",
             "75 ÷ 6 = 12 r 3: 12 full boxes (round down)"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Some of these do not share out evenly. The left-over is called the",
            "  remainder.",
            "- The story tells you what to do with it: round up, round down, or",
            "  say what is left over.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 23 each, 3 left over. (k) 15 vans - 14 vans",
            "leave 3 people behind, so round up. (l) 12 full boxes - the 3 spare",
            "eggs cannot fill a box, so round down. Three remainders, three",
            "different decisions. Level 5 VC2M5N07 (interpret the remainder).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who answer 14 vans. Ask: where do the last 3",
            "  people sit? In (l), students who answer 13: is the 13th box full?",
        ],
        blurb="Level 5: remainders",
        worked_heading="Worked example - remainders",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Number: Share or Group? Divide",
    header_notes=[
        "SAY:",
        "- Yesterday we put equal groups together. Today we split a total into",
        "  equal groups.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 8, Session 3 of 4. The hardest move of the week: the same",
        "equal-groups bar, but the total is known and a group is missing.",
        "",
        "PRIOR KNOWLEDGE: times tables and the related division facts; the",
        "division bracket from Term 3 fluency. If it feels new, that is okay -",
        "the I Do models every step, and the re-teach slides use MAB.",
        "",
        "TIMING (about 58 of 60 min): Review + Do Now 5, Fluency 7, Launch +",
        "Our Week 5, LI/SC + vocab 5, I Do 6, Hinge 3, I Do + We Do 9, Hinge 3,",
        "Your Turn 12, Exit + Reflect 3. Short of time: skip the Do Now, take the",
        "vocab cards in 1 minute each, and keep Your Turn to Parts 1 and 2.",
        "",
        "DECISION POINTS: Hinge 1 (what the answer means), Hinge 2 (rename the",
        "leftover tens), Exit Ticket.",
    ],
    review_focus="Maps: Show Day Grid References",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Maps from Week 6.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of grid references, then a two-item Do Now from",
        "Session 2. About 5 minutes in all.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Share or Group?",
    launch_materials="12 counters per pair, and MAB",
    launch_notes=[
        "SAY:",
        "- For the Launch, 12 counters per pair. Act it out with me.",
        "",
        "DO:",
        "- 12 counters per pair. MAB on the tables for re-teach 2.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 3)),
    intention="We are learning to solve sharing and grouping problems by dividing "
              "and checking with multiplication.",
    criteria=["share or make equal groups to divide, like 12 ÷ 3.",
              "write a ÷ and a × sentence for a division story.",
              "divide in the bracket, rename tens, and answer in a sentence."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: sharing fairly is everywhere - teams, lollies, money.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is Level 2 (sharing and grouping with counters). Criterion",
        "2 is the VC2M3N08 move - both sentences. Criterion 3 is the written",
        "method (VC2M4N06), division with no remainder.",
    ],
    word_a="Share",
    word_b="Inverse",
    mini_a=mini_share,
    mini_b=mini_inverse,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_share,
    vocab_b=vocab_inverse,
    explore_title="Share or Group? Divide",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) for students who need the",
        "  groups drawn. The Extension is optional paper for early finishers.",
        "- Keep counters and MAB on the tables.",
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
    exit_questions=("92 apples are shared into 4 boxes. How many in each box? "
                    "Write ÷ and ×.",
                    "45 kids make groups of 3. Sam says there are 135 groups. "
                    "Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: draw it, write the divide and times sentences, solve it.",
        "- Question 2: find Sam's mistake and fix it.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 92 divided by 4 = 23 apples in each box; 4 x 23 = 92. Sam",
        "multiplied 45 x 3. The total is known, so divide: 45 divided by 3 = 15",
        "groups.",
        "",
        "SORT THE BOARDS for next session:",
        "- Question 1 wrong: tomorrow's Do Now item 1 is division - sit with",
        "  these students for it, with MAB to trade the leftover ten.",
        "- Question 2 wrong: note for a Session 4 teacher table (choosing the",
        "  operation).",
    ],
    reflect_criteria=["I can share or make equal groups to divide.",
                      "I can write a ÷ and a × sentence for a story.",
                      "I can divide in the bracket and answer in a sentence."],
    reflect_question="Turn and talk: how do you check a division? What was tricky "
                     "today?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how do you check a division? What was",
        "  tricky today, and what will you do next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: multiply the answer by the divisor and get back to the",
        "total. Tomorrow mixes all three kinds of problem.",
    ],
)
