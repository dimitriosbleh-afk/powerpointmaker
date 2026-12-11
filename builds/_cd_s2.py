"""
Session 2 - Chance Experiments (Year 3/4, Term 4 Week 9).

Core: VC2M3P02 / VC2M4P02 - conduct repeated chance experiments, identify the
possible outcomes, record the results and discuss the variation (coins, a
spinner with equal parts, dice); VC2M3ST01 - record the data in a frequency
table; VC2M4P01 - identify independent or dependent events (5 heads in a row;
taking a lolly without putting it back).

Floor: VC2M2ST01 - sort a list into categories and count with tallies.
Ceiling: VC2M5P02 - use frequency to estimate likelihood ("3 out of 10"), and
compare a fair dice with one that repeats a number.

Hinge 1 checks variation in a small sample; Hinge 2 checks independence.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, RED, capture, clock_face, digital_box, step_chip,
    textbox,
)
import _frac_vis as V
import _cd_vis as CD
from _cd_vis import option_row, ring
from _cd_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)


# ======================================================================================
# Daily Review - time to the minute and duration
# ======================================================================================

def _clock(hour, minute):
    def draw(sl, x, y, w, h):
        clock_face(sl, x + w - 0.62, y + 0.50, 0.56, hour, minute)
    return draw


def _digital(text):
    def draw(sl, x, y, w, h):
        digital_box(sl, x + w - 1.75, y + 0.18, 1.65, 0.70, text, size=30)
    return draw


def _duration(sl, x, y, w, h):
    digital_box(sl, x + w - 3.30, y + 0.18, 1.40, 0.62, "2:15", size=26)
    textbox(sl, x + w - 1.88, y + 0.18, 0.40, 0.62, "->", size=20, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER, anchor=CD.MSO_ANCHOR.MIDDLE)
    digital_box(sl, x + w - 1.45, y + 0.18, 1.40, 0.62, "2:50", size=26)


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Time to the Minute",
        "Read each time. Answer on your whiteboard.",
        [
            {"q": "What time is it?", "a": "3:47  (13 minutes to 4)",
             "draw": _clock(3, 47)},
            {"q": "What time is it?", "a": "8:22  (22 minutes past 8)",
             "draw": _clock(8, 22)},
            {"q": "Say it in words: past or to?", "a": "22 minutes to 7",
             "draw": _digital("6:38")},
            {"q": "How long from start to end?", "a": "35 minutes",
             "draw": _duration},
        ],
        [
            "SAY:",
            "- Daily Review. Time to the minute.",
            "- Short hand: the hour. Long hand: count the minutes by fives, then",
            "  ones.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "- Question 4: count on from 2:15. 15 minutes to 2:30, 20 more to 2:50.",
            "",
            "CLICK 1 - 3:47, or 13 minutes to 4.",
            "CLICK 2 - 8:22, or 22 minutes past 8.",
            "CLICK 3 - 6:38 is 22 minutes to 7.",
            "CLICK 4 - 35 minutes.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of time. Keep it brisk - about 4 minutes.",
            "",
            "WATCH FOR:",
            "- 3:47 read as 4:47: the hour hand is nearly at 4 but has not passed",
            "  it yet. The hour is still 3.",
        ],
        question_size=21,
        answer_size=21,
    )


def do_now_1(prs):
    return do_now(
        prs, "Chance Words",
        [
            {"q": "A spinner is all blue. Landing on blue is ...?",
             "a": "certain"},
            {"q": "Mia: rolling a 1 is impossible because it is only on one face. Fix it.",
             "a": "It can happen: unlikely, not impossible."},
        ],
        [
            "SAY:",
            "- Do Now, from yesterday. Write it... chin it... show me.",
            "",
            "CLICK 1 - certain: every part is blue.",
            "CLICK 2 - a 1 is on the dice, so it can happen. Unlikely.",
            "",
            "TEACHER NOTES:",
            "Item 2 is the error from yesterday's exit ticket. Sit with the",
            "students who got that wrong.",
        ])


# ======================================================================================
# Number Fluency - 2-digit x 2-digit with the magic zero
# ======================================================================================

FLUENCY_FOCUS = "Vertical Multiplication: The Magic Zero"

FLUENCY_MODEL = dict(
    title="I Do: 36 × 24",
    icon_name="teacher",
    top=36, bottom=24, rows=2,
    prompt="Two rows: times the ones, then times the tens. Then add.",
    steps=[
        {"hl": [(0, 3), (1, 3)], "put": [(2, 3, "4")], "above": {2: (0, "2")},
         "text": "Row 1: 6 x 4 = 24 ones. Write 4.",
         "flag": "RENAME: 20 ones = 2 tens."},
        {"hl": [(0, 2), (1, 3)], "put": [(2, 2, "4"), (2, 1, "1")],
         "text": "3 x 4 = 12 tens, add 2 = 14 tens. Row 1: 144.",
         "flag": "RENAME: 10 tens = 1 hundred."},
        {"magic": (3, 3), "strike": [(2, 0)],
         "text": "Row 2: the 2 is 2 tens. Write the magic zero.",
         "flag": "MAGIC ZERO. Cross out the old renamed 2."},
        {"hl": [(0, 3), (1, 2)], "put": [(3, 2, "2")], "above": {2: (1, "1")},
         "text": "6 x 2 = 12. Write 2 in the tens.",
         "flag": "RENAME: 10 tens = 1 hundred."},
        {"hl": [(0, 2), (1, 2)], "put": [(3, 1, "7")],
         "text": "3 x 2 = 6, add 1 = 7. Row 2 is 720."},
        {"put": [(4, 1, "8"), (4, 2, "6"), (4, 3, "4")],
         "text": "Add: 144 + 720 = 864. Check: 40 x 20 = 800."},
    ],
    answer="36 × 24 = 864",
    note_lines=[
        "SAY:",
        "- Watch me multiply 36 by 24. Two rows, then add.",
        "- Row 1 is 36 times 4. 6 times 4 is 24. Write 4, rename 2 tens.",
        "- 3 tens times 4 is 12 tens, plus 2 is 14 tens. Row 1 is 144.",
        "- Row 2 is 36 times 20, because the 2 is in the tens. So first I write",
        "  the magic zero in the ones. I cross out the old renamed 2 - it is",
        "  used up.",
        "- 6 times 2 is 12. Write 2, rename 1. 3 times 2 is 6, plus 1 is 7.",
        "  Row 2 is 720.",
        "- Add the rows. 144 plus 720 is 864.",
        "",
        "THINK ALOUD:",
        "- Which digit am I multiplying by? Ones or tens? Tens means magic zero",
        "  first.",
        "- Does 864 make sense? 40 times 20 is 800. Yes.",
        "",
        "CHECK (mid-model): before click 3 - boards: why does row 2 start with",
        "a zero? Write it... chin it... show me. Expect: we are times-ing by",
        "tens, 20 not 2.",
        "",
        "CLICK 1 - row 1 ones, and the rename.",
        "CLICK 2 - row 1 tens: 144.",
        "CLICK 3 - the magic zero, and the old rename crossed out.",
        "CLICK 4 - row 2: 6 x 2, and the rename.",
        "CLICK 5 - row 2: 720.",
        "CLICK 6 - add the rows.",
        "CLICK 7 - the answer.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 26 × 13",
    icon_name="whiteboard",
    top=26, bottom=13, rows=2,
    prompt="Set it out on your whiteboard. Row 1, magic zero, row 2, add.",
    steps=[
        {"hl": [(0, 3), (1, 3)], "put": [(2, 3, "8")], "above": {2: (0, "1")},
         "text": "Row 1: 6 x 3 = 18. Write 8.",
         "flag": "RENAME: 10 ones = 1 ten."},
        {"hl": [(0, 2), (1, 3)], "put": [(2, 2, "7")],
         "text": "2 x 3 = 6, add 1 = 7. Row 1 is 78."},
        {"magic": (3, 3), "strike": [(2, 0)],
         "text": "Row 2: the 1 is 1 ten. Write the magic zero.",
         "flag": "MAGIC ZERO. Cross out the old renamed 1."},
        {"hl": [(0, 3), (0, 2), (1, 2)], "put": [(3, 2, "6"), (3, 1, "2")],
         "text": "6 x 1 = 6. 2 x 1 = 2. Row 2 is 260."},
        {"put": [(4, 1, "3"), (4, 2, "3"), (4, 3, "8")],
         "text": "Add: 78 + 260 = 338. 7 + 6 = 13 tens.",
         "flag": "RENAME: 10 tens = 1 hundred."},
    ],
    answer="26 × 13 = 338",
    note_lines=[
        "SAY:",
        "- Your turn. 26 times 13. Set it out on your whiteboard.",
        "- Row 1 is times 3. Row 2 is times 1 ten - magic zero first.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 2 minutes. Scan boards for the magic zero in row 2.",
        "- Reveal one step at a time so students check their own set-out.",
        "",
        "CLICK 1 - row 1 ones, and the rename.",
        "CLICK 2 - row 1: 78.",
        "CLICK 3 - the magic zero.",
        "CLICK 4 - row 2: 260.",
        "CLICK 5 - add the rows, with a rename.",
        "CLICK 6 - the answer.",
        "",
        "WATCH FOR:",
        "- 104 (78 + 26): the student forgot the magic zero, so row 2 is 26",
        "  instead of 260. Ask: is that 1 a one or a ten?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: The Magic Zero",
    worked=dict(
        top=23, bottom=14, rows=2, answers={2: 92, 3: 230, 4: 322},
        above={2: (0, "1")}, strikes=[(2, 0)], magic=(3, 3),
        caption="23 × 14 = 322",
        hints=["First, row 1: 23 x 4 = 92.",
               "Next, magic zero, then 23 x 1 ten = 230.",
               "Then, add the rows: 92 + 230 = 322."],
    ),
    questions=[
        ("53 × 4", "212"),
        ("21 × 13", "273"),
        ("24 × 12", "288"),
        ("35 × 14", "490"),
        ("47 × 23", "1081"),
        ("68 × 35", "2380"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Number 1 is one row. From number 2: row 1, magic zero, row 2, add.",
        "",
        "DO:",
        "- 5 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Q2 and Q3 have no renames. Q5 renames in both rows and again when",
        "adding the rows (141 + 940: 1 + 9 hundreds = 10 hundreds).",
    ],
    footer="Row 1, magic zero, row 2, then add.",
)


# ======================================================================================
# Launch - same coin, different results
# ======================================================================================

def launch(prs):
    def draw(sl):
        CD.coin(sl, 11.30, 2.70, 0.95, "H")
        CD.coin(sl, 11.30, 3.80, 0.95, "T")
        base, late = CD.grid_table(
            sl, 1.20, 2.65, [2.40, 3.60, 3.60],
            [["Pair", "Heads", "Tails"],
             ["Pair A", ("tally", 6), ("tally", 4)],
             ["Pair B", ("tally", 3), ("tally", 7)],
             ["Pair C", ("tally", 5), ("tally", 5)]],
            row_h=0.72, size=20, head_fill=CHALK, tally_h=0.46,
            hide={(r, c) for r in (1, 2, 3) for c in (1, 2)})
        nums = {1: (6, 4), 2: (3, 7), 3: (5, 5)}
        steps = []
        for r in (1, 2, 3):
            steps.append(capture(sl, lambda r=r: [
                textbox(sl, 1.20 + 2.40 + 2.60, 2.65 + r * 0.72, 0.90, 0.72,
                        str(nums[r][0]), size=22, bold=True, color=BLUE,
                        anchor=CD.MSO_ANCHOR.MIDDLE),
                textbox(sl, 1.20 + 6.00 + 2.60, 2.65 + r * 0.72, 0.90, 0.72,
                        str(nums[r][1]), size=22, bold=True, color=BLUE,
                        anchor=CD.MSO_ANCHOR.MIDDLE)])
                + late[(r, 1)] + late[(r, 2)])
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.80, 5.85, 11.70,
            "Same coin, different results. That is called variation.", size=21,
            h=0.68)))
        return steps

    return built(
        prs, "Toss a Coin 10 Times", "materials", draw,
        [
            "SAY:",
            "- Predict first: if you toss a coin 10 times, how many heads?",
            "  Write it... chin it... show me.",
            "- Now test it. Toss your coin 10 times with your partner. Tally",
            "  heads and tails on your board.",
            "- Here are three pairs from another class. Same kind of coin.",
            "- Turn and tell: are the results the same? Is a coin broken?",
            "",
            "DO:",
            "- Give out one coin per pair. 3 minutes to toss and tally.",
            "- Record three or four pairs from your class on the board too.",
            "- Cold call: Why are they different? I think ... because ...",
            "",
            "CLICK 1 - Pair A: 6 heads, 4 tails.",
            "CLICK 2 - Pair B: 3 heads, 7 tails.",
            "CLICK 3 - Pair C: 5 heads, 5 tails.",
            "CLICK 4 - the word for it: variation.",
            "",
            "TEACHER NOTES:",
            "This is the hands-on experiment for VC2M3P02: conduct repeated",
            "trials, record, discuss variation. Most predictions will be 5;",
            "few pairs get exactly 5. That surprise is the hook.",
        ],
        prompt="Predict: how many heads in 10 tosses? Then toss, tally and compare.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_outcome(sl, cx, top, cw, ch):
    for i in range(6):
        CD.dice(sl, cx - 1.95 + i * 0.66, top + 0.60, 0.56, i + 1)
    textbox(sl, cx - 2.10, top + 1.60, 4.20, 0.40, "6 possible outcomes",
            size=16, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_independent(sl, cx, top, cw, ch):
    for i in range(3):
        CD.coin(sl, cx - 1.85 + i * 0.78, top + 0.55, 0.66, "H", size=20)
    textbox(sl, cx + 0.50, top + 0.55, 1.40, 0.66, "-> ?", size=30, bold=True,
            color=RED, anchor=CD.MSO_ANCHOR.MIDDLE)
    textbox(sl, cx - 2.10, top + 1.60, 4.20, 0.40, "the coin can't remember",
            size=16, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Outcome. One thing that can happen. A dice has 6 outcomes.",
    "- Independent. What happened before does not change the chance now.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Outcome is from VC2M3P02 (identify and describe possible outcomes).",
    "Independent and dependent are from VC2M4P01. Dependent is taught as the",
    "non-example on the Independent card.",
]


def vocab_outcome(prs):
    def example(sl, x, y, w, h):
        CD.coin(sl, x + 1.10, y + 0.45, 1.30, "H")
        CD.coin(sl, x + 2.90, y + 0.45, 1.30, "T")

    def nonexample(sl, x, y, w, h):
        CD.spinner(sl, x + 1.70, y + 1.15, 1.05, ["red", "blue"], size=16)
        textbox(sl, x + 3.05, y + 0.70, 2.20, 0.90, "purple?", size=30, bold=True,
                color=RED, anchor=CD.MSO_ANCHOR.MIDDLE)

    return vocab_card(
        prs, "Outcome",
        "An outcome is one thing that can happen in a chance experiment.",
        ["A coin has 2 outcomes:", "heads or tails."],
        ["There is no purple part.", "Purple is not an outcome."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Outcome. Say it with me.",
            "- Toss a coin. What can happen? Heads or tails. Those are the 2",
            "  outcomes.",
            "- Non-example: this spinner is red and blue. Purple is not an",
            "  outcome - it can never happen.",
            "",
            "DO:",
            "- Ask: what are the outcomes of rolling a dice? Boards. Write it...",
            "  chin it... show me. Expect 1, 2, 3, 4, 5, 6.",
            "",
            "WATCH FOR:",
            "- Students who list only the outcomes they want, like just 6.",
        ])


def vocab_independent(prs):
    def example(sl, x, y, w, h):
        for i in range(4):
            CD.coin(sl, x + 0.30 + i * 0.86, y + 0.35, 0.72, "H", size=22)
        textbox(sl, x + 0.25, y + 1.30, 4.90, 0.90,
                ["Next toss: heads or tails,", "same chance as always."],
                size=17, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        CD.bag(sl, x + 0.35, y + 0.15, 1.60, 1.55, [("red", 3), ("blue", 1)],
               ball=0.32, per_row=2)
        textbox(sl, x + 2.05, y + 0.62, 0.70, 0.60, "->", size=26, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        CD.bag(sl, x + 2.85, y + 0.15, 1.60, 1.55, [("red", 2), ("blue", 1)],
               ball=0.32, per_row=2)
        textbox(sl, x + 0.10, y + 1.95, 5.10, 0.70, "Eat a red one. The bag changed.",
                size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Independent",
        "Independent: what happened before does NOT change the chance next time.",
        ["Toss a coin again. It has", "the same 2 sides: independent."],
        ["Keep the lolly: the chance", "changes. That is dependent."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Independent. Say it with me.",
            "- I tossed 4 heads. Next toss, the coin still has one head and one",
            "  tail. The last tosses do not change it. Independent.",
            "- Non-example: a bag of 3 red and 1 blue lollies. I take a red one and",
            "  eat it. Now the bag has 2 red and 1 blue. The chance changed. That is",
            "  dependent - it depends on what happened before.",
            "",
            "DO:",
            "- Ask: how could we make the lolly draw independent? Turn and tell,",
            "  then cold call. Expect: put the lolly back.",
            "",
            "WATCH FOR:",
            "- Students who think the coin is due a tail. This is Hinge 2.",
        ])


# ======================================================================================
# I Do - a spinner experiment in a frequency table
# ======================================================================================

SPINS = [("red", 7), ("blue", 4), ("yellow", 3), ("green", 6)]


def i_do_1(prs):
    def draw(sl):
        CD.spinner(sl, 2.45, 3.05, 1.05, ["red", "blue", "yellow", "green"],
                   pointer=30, size=14)
        rows = [["Outcome", "Tally", "Frequency"]]
        rows += [[name, ("tally", n), str(n)] for name, n in SPINS]
        rows.append(["Total", "", "20"])
        base, late = CD.grid_table(
            sl, 5.30, 1.95, [2.00, 3.40, 2.00], rows, row_h=0.62, size=19,
            head_fill=CHALK, tally_h=0.40,
            hide={(r, c) for r in range(1, 6) for c in range(3)} - {(5, 1)})
        texts = ["List the outcomes.", "Spin 20 times. Tally.",
                 "Count each tally.", "Add: the total."]
        steps = []
        cols = [[(r, 0) for r in range(1, 6)], [(r, 1) for r in range(1, 5)],
                [(r, 2) for r in range(1, 5)], [(5, 2)]]
        for i, cells in enumerate(cols):
            def go(i=i, cells=cells):
                made = [s for cell in cells for s in late.get(cell, [])]
                made.append(step_chip(sl, 0.65, 4.25 + i * 0.50, "Step %d" % (i + 1),
                                      w=1.15))
                made.append(textbox(sl, 1.90, 4.25 + i * 0.50, 3.20, 0.55,
                                    texts[i], size=17, bold=True, color=BLACK,
                                    anchor=CD.MSO_ANCHOR.MIDDLE))
                return made
            steps.append(capture(sl, lambda go=go: go()) + [
                s for cell in cells for s in late.get(cell, [])])
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.65, 6.38, 12.05,
            "Equal parts: we expected about 5 each. We got 7, 4, 3, 6. Results vary.",
            size=19, h=0.56)))
        return steps

    return built(
        prs, "I Do: A Spinner Experiment", "teacher", draw,
        [
            "SAY:",
            "- A spinner with 4 equal parts. First I list the outcomes: red, blue,",
            "  yellow, green.",
            "- I spun it 20 times and tallied each spin in gates of five.",
            "- Now I count each tally. That number is the frequency: how many times",
            "  it happened.",
            "- Add the frequencies: 7 plus 4 plus 3 plus 6 is 20. That matches my",
            "  20 spins, so I did not miss any.",
            "- The parts are equal, so I expected about 5 each. I got 7, 4, 3 and 6.",
            "  The results vary. That is normal in chance.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What could happen? List every outcome first.",
            "- Does my total match the number of spins?",
            "",
            "CHECK (mid-model): before click 3 - boards: how many in the red tally?",
            "Write it... chin it... show me. Expect 7.",
            "",
            "CLICK 1 - the outcomes.",
            "CLICK 2 - the tallies.",
            "CLICK 3 - the frequencies.",
            "CLICK 4 - the total.",
            "CLICK 5 - what we expected, and the variation.",
            "",
            "TEACHER NOTES:",
            "Success criteria 1 and 2. Spin a real spinner a few times as you go.",
            "Point to the Our Week questions: What did we get?",
        ],
        prompt="What could happen? Spin it 20 times and record what we get.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "Yes - red came up most"), ("B", "No - equal parts, results vary"),
               ("C", "Yes - the spinner is broken"), ("D", "No - yellow is due next")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=0.95, size=16)

        def picture():
            made = [ring(sl, centres[1][0], centres[1][1], 3.00, 1.18)]
            made += CD.spinner(sl, 1.85, 4.25, 0.85, ["red", "blue", "yellow",
                                                      "green"], size=12)
            made.append(textbox(sl, 3.00, 3.55, 4.20, 1.40,
                                ["4 equal parts.", "Each colour has the",
                                 "same chance."], size=18, bold=True, color=CHALK))
            return made

        def class_data():
            base, _ = CD.grid_table(
                sl, 7.20, 3.45, [1.15, 0.92, 0.92, 0.92, 0.98],
                [["Spins", "red", "blue", "yel.", "green"],
                 ["20", "7", "4", "3", "6"], ["200", "52", "48", "49", "51"]],
                row_h=0.50, size=16, head_fill=CHALK)
            return base + [textbox(sl, 7.20, 4.98, 5.00, 0.38,
                                   "More spins: closer to equal.", size=16,
                                   bold=True, color=GREEN)]

        return [capture(sl, picture), capture(sl, class_data)]

    return hinge(
        prs, "Is Ella right?",
        "Ella's 20 spins: red 7, blue 4, yellow 3, green 6. Is red more likely?",
        draw,
        "A few spins tell the whole story",
        "A trusts 20 spins. Small sets of results vary a lot. Look at the spinner: "
        "equal parts mean equal chance. More spins get closer to equal.",
        [
            "SAY:",
            "- Ella spun this spinner 20 times. Red came up 7 times.",
            "- She says red is more likely. Is she right? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option and the spinner.",
            "CLICK 2 - 20 spins against 200 spins.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know the spinner is fair because ...",
            "",
            "TEACHER NOTES:",
            "The 200-spin row is an illustrative sample result, not real class",
            "data. It shows results settling as trials grow.",
        ],
    )


def reteach_1(prs):
    cats = ["red", "blue", "yel.", "green"]
    fills = [CD.COLOURS[c] for c in ("red", "blue", "yellow", "green")]

    def draw(sl):
        CD.column_graph(sl, 0.80, 2.10, 5.60, 3.35, cats, [7, 4, 3, 6], 8, 2,
                        title="20 spins", y_label=None, size=15, fills=fills)
        CD.column_graph(sl, 6.95, 2.10, 5.60, 3.35, cats, [52, 48, 49, 51], 60, 10,
                        title="200 spins", y_label=None, size=15, fills=fills)
        V.answer_banner(sl, 0.80, 5.70, 11.75,
                        "A few spins vary a lot. Lots of spins get close to equal.",
                        size=22, h=0.66)

    return reteach(
        prs, "Few Spins or Lots of Spins?",
        "The same fair spinner, spun 20 times and then 200 times.",
        draw,
        [
            "SAY:",
            "- The same spinner with 4 equal parts. On the left, 20 spins: the",
            "  columns are very different heights.",
            "- On the right, 200 spins: the columns are nearly the same height.",
            "- With only a few spins, results vary a lot. That does not mean the",
            "  spinner is unfair. Look at the spinner first: equal parts.",
            "",
            "DO:",
            "- Pool the class: each pair calls out its heads and tails from the",
            "  Launch. Add them on the board. Compare one pair's 10 tosses with",
            "  the class total - the total is much closer to half and half.",
            "- Try next on boards: a fair coin gave 7 heads in 10 tosses. Is the",
            "  coin unfair? Expect no - 10 tosses vary.",
            "- The 200-spin numbers are an illustrative sample.",
        ],
    )


# ======================================================================================
# We Do - independent and dependent events
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        V.panel(sl, 0.60, 2.10, 5.90, 3.80)
        V.panel(sl, 6.85, 2.10, 5.90, 3.80)
        textbox(sl, 0.75, 2.18, 5.60, 0.44, "Toss a coin", size=20, bold=True,
                color=CHALK)
        textbox(sl, 7.00, 2.18, 5.60, 0.44, "Take a lolly and eat it", size=20,
                bold=True, color=CHALK)

        def chip(x, text, fill):
            return [CD._rect(sl, x, 5.20, 3.00, 0.56, fill, line=None,
                             kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                    CD._label(sl, x, 5.20, 3.00, 0.56, text, 20, color=CD.WHITE)]

        return [
            capture(sl, lambda: [s for i in range(5) for s in CD.coin(
                sl, 0.85 + i * 0.80, 2.80, 0.68, "H", size=20)]),
            capture(sl, lambda: CD.coin(sl, 1.80, 3.80, 0.80, "H", size=24)
                    + CD.coin(sl, 3.00, 3.80, 0.80, "T", size=24)
                    + [textbox(sl, 3.95, 3.70, 2.50, 1.00,
                               ["Next toss:", "same chance"], size=17, bold=True,
                               color=GREEN)]),
            capture(sl, lambda: chip(2.05, "independent", GREEN)),
            capture(sl, lambda: CD.bag(sl, 7.30, 2.75, 1.85, 1.95,
                                       [("red", 3), ("blue", 1)], ball=0.36,
                                       per_row=2, label="3 red, 1 blue", size=15)),
            capture(sl, lambda: [textbox(sl, 9.20, 3.25, 0.80, 0.60, "->", size=28,
                                         bold=True, color=CHALK,
                                         align=PP_ALIGN.CENTER)]
                    + CD.bag(sl, 10.10, 2.75, 1.85, 1.95, [("red", 2), ("blue", 1)],
                             ball=0.36, per_row=2, label="2 red, 1 blue", size=15)),
            capture(sl, lambda: chip(8.30, "dependent", RED)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.10, 12.15,
                "Same things to pick from each time? Independent. Changed? Dependent.",
                size=19, h=0.64)),
        ]

    return built(
        prs, "I Do: Does the Last Result Matter?", "teacher", draw,
        [
            "SAY:",
            "- I tossed a coin 5 times and got 5 heads.",
            "- Next toss? The coin still has one head and one tail. It cannot",
            "  remember. Same chance as always. The tosses are independent.",
            "- Now a bag of lollies: 3 red, 1 blue. I take a red and eat it.",
            "- Now the bag has 2 red and 1 blue. What I took out changed what is",
            "  left. The next pick depends on the last one. Dependent.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is everything still there to pick from? Then it is independent.",
            "- Did the last result take something away? Then it is dependent.",
            "",
            "CHECK (mid-model): before click 5 - boards: after I eat a red one,",
            "how many reds are left? Write it... chin it... show me. Expect 2.",
            "",
            "CLICK 1 - five heads in a row.",
            "CLICK 2 - the next toss: same chance.",
            "CLICK 3 - independent.",
            "CLICK 4 - the lolly bag.",
            "CLICK 5 - after eating a red one.",
            "CLICK 6 - dependent.",
            "CLICK 7 - the rule.",
            "",
            "TEACHER NOTES:",
            "Success criterion 3, VC2M4P01. Act the lolly bag out with counters:",
            "take one out and keep it in your hand.",
        ],
        prompt="Does what happened last time change the chance next time?",
    )


DEP_EVENTS = [
    ("Roll a dice, then roll it again.", "independent"),
    ("Pick a card, keep it, pick another.", "dependent"),
    ("Toss a coin after 3 tails.", "independent"),
    ("Pick a name from a hat. Do not put it back. Pick again.", "dependent"),
]


def we_do_2(prs):
    def draw(sl):
        steps = []
        for i, (text, kind) in enumerate(DEP_EVENTS):
            x = 0.70 + (i % 2) * 6.05
            y = 2.15 + (i // 2) * 1.85
            CD.card(sl, x, y, 5.80, 1.00, text, size=19)
            steps.append(capture(sl, lambda x=x, y=y, kind=kind: [
                CD._rect(sl, x + 1.40, y + 1.10, 3.00, 0.56,
                         GREEN if kind == "independent" else RED, line=None,
                         kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                CD._label(sl, x + 1.40, y + 1.10, 3.00, 0.56, kind, 20,
                          color=CD.WHITE)]))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.70, 6.05, 11.85,
            "Put back or start again? Independent. Kept out? Dependent.", size=20,
            h=0.64)))
        return steps

    return built(
        prs, "We Do: Independent or Dependent?", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first one. Roll a dice, then roll it again. The dice",
            "  has the same 6 faces. Independent.",
            "- Your turn. For the other three, write I for independent or D for",
            "  dependent on your board.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does card 1. Students do cards 2 to 4 on boards.",
            "- After click 4, cold call: How do you know the hat is dependent?",
            "  Then: Do you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - roll again: independent (teacher).",
            "BEFORE CLICK 2 - boards: cards 2, 3 and 4.",
            "CLICK 2 - keep the card: dependent.",
            "CLICK 3 - coin after 3 tails: independent.",
            "CLICK 4 - name not put back: dependent.",
            "CLICK 5 - the rule.",
            "",
            "TEACHER NOTES:",
            "Faded example. The hat card links to the VC2M3P01 elaboration about",
            "10 names drawn and replaced - ask what changes if we replace them.",
        ],
        prompt="Independent (I) or dependent (D)? Write I or D for each card.",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "Tails is more likely"), ("B", "Heads is more likely"),
               ("C", "Same chance for both"), ("D", "Heads is impossible")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=0.95, size=18)

        def picture():
            made = [ring(sl, centres[2][0], centres[2][1], 3.00, 1.18)]
            for i in range(5):
                made += CD.coin(sl, 0.95 + i * 0.82, 3.55, 0.70, "H", size=20)
            made.append(textbox(sl, 5.15, 3.55, 0.80, 0.70, "->", size=26,
                                bold=True, color=CHALK, anchor=CD.MSO_ANCHOR.MIDDLE))
            made += CD.coin(sl, 5.95, 3.50, 0.80, "H", size=24)
            made += CD.coin(sl, 6.90, 3.50, 0.80, "T", size=24)
            made.append(textbox(sl, 7.90, 3.45, 4.50, 0.95,
                                ["Every toss: 1 head side,", "1 tail side."],
                                size=18, bold=True, color=CHALK))
            return made

        return [
            capture(sl, picture),
            capture(sl, lambda: V.answer_banner(
                sl, 0.95, 4.65, 11.45,
                "C: the coin cannot remember. Each toss is independent.", size=21,
                h=0.56)),
        ]

    return hinge(
        prs, "What about the next toss?",
        "Sam tossed a coin 5 times and got 5 heads. What is true about the 6th toss?",
        draw,
        "Tails is due",
        "A thinks the coin has to even out, so tails is due. The coin has no "
        "memory. Every toss has the same 2 sides, so heads and tails have the same "
        "chance every time.",
        [
            "SAY:",
            "- Sam tossed 5 heads in a row. What is true about the next toss?",
            "- Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option and the coins.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose C - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose C: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "This is the VC2M4P01 elaboration, word for word: discuss whether a",
            "tail is more likely after 5 heads. B (heads is on a streak) is the",
            "same mistake the other way round.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        CD.bag(sl, 0.95, 2.25, 2.00, 2.10, [("red", 2), ("blue", 2)], ball=0.42,
               per_row=2, label="Start: 2 red, 2 blue", size=16)
        V.panel(sl, 3.60, 2.15, 4.30, 3.10)
        V.panel(sl, 8.30, 2.15, 4.30, 3.10)
        textbox(sl, 3.75, 2.22, 4.00, 0.45, "Take a red. PUT IT BACK.", size=17,
                bold=True, color=GREEN)
        CD.bag(sl, 4.85, 2.80, 1.80, 1.85, [("red", 2), ("blue", 2)], ball=0.40,
               per_row=2)
        textbox(sl, 3.75, 4.70, 4.00, 0.45, "Same bag: independent", size=17,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, 8.45, 2.22, 4.00, 0.45, "Take a red. KEEP IT.", size=17,
                bold=True, color=RED)
        CD.bag(sl, 9.55, 2.80, 1.80, 1.85, [("red", 1), ("blue", 2)], ball=0.40,
               per_row=2)
        textbox(sl, 8.45, 4.70, 4.00, 0.45, "Bag changed: dependent", size=17,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.60, 11.65,
                        "A coin is always put back - its 2 sides never change.",
                        size=22, h=0.66)

    return reteach(
        prs, "Put It Back or Keep It?",
        "Same bag, two ways to pick again.",
        draw,
        [
            "SAY:",
            "- A bag with 2 red and 2 blue. I take a red.",
            "- If I put it back, the bag is the same as before. Same chance.",
            "  Independent.",
            "- If I keep it, the bag now has 1 red and 2 blue. The chance changed.",
            "  Dependent.",
            "- A coin is like always putting it back. The 2 sides never change.",
            "",
            "DO:",
            "- Do it with counters in a real bag. Students predict each time.",
            "- Try next on boards: after 3 heads, Kim says tails is more likely.",
            "  True? Expect no - same chance, each toss is independent.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_tally(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.28, "Tosses: H T H H T", size=13, bold=True,
            color=BLACK)
    CD.grid_table(sl, x + 0.05, y + 0.32, [0.70, 1.30, 0.90],
                  [["H", ("tally", 3), "3"], ["T", ("tally", 2), "2"]],
                  row_h=0.32, size=13, head_fill=None, tally_h=0.22,
                  colours={(0, 2): GREEN, (1, 2): GREEN})


def _ex_table(sl, x, y, w, h):
    CD.grid_table(sl, x + 0.02, y + 0.02, [0.75] + [0.45] * 6,
                  [["Face", "1", "2", "3", "4", "5", "6"],
                   ["Times", "4", "6", "5", "3", "7", "5"]],
                  row_h=0.28, size=12, head_fill=CHALK)
    textbox(sl, x, y + 0.66, w, 0.26, "Dice results. e.g. 1 came up 4 times.", size=12,
            bold=True, color=GREEN)


def _ex_dep(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.30, "Toss a coin twice.", size=13, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.30, w, 0.30, "Same 2 sides each time.", size=13,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.62, w, 0.30, "independent", size=15, bold=True,
            color=GREEN)


PART = {"ex_h": 1.40, "q_size": 13, "a_size": 13, "a_dy": 0.44, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, read the list.", "Next, tally each colour.",
                "Then, count each tally."],
         worked=_ex_tally,
         questions=[("R B R G R B R G R R. How many R?", "6 red"),
                    ("How many B? How many G?", "2 blue, 2 green"),
                    ("How many spins in total?", "10 spins")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, read the table.", "Next, find most and least.",
                "Then, explain with a reason."],
         worked=_ex_table,
         questions=[("How many rolls in total?", "30 rolls"),
                    ("Which number came up most? Least?", "5 most, 4 least"),
                    ("Is 5 more likely next roll? Why?", "No: same chance each face")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, read the event.", "Next, does it change the chance?",
                "Then, write I or D."],
         worked=_ex_dep,
         questions=[("Roll a dice, then roll again.", "independent"),
                    ("Take a lolly, eat it, take another.", "dependent"),
                    ("Spin a spinner after 4 reds in a row.", "independent")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Record and Explain", YOU_DO_PARTS,
        top_line="Grid book. Draw a tally table for Part 1. Start with Part 1.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Part 1: rule up a tally table - outcome, tally, frequency.",
            "- Part 2 and Part 3 need a reason: I know ... because ...",
            "",
            "DO:",
            "- 11 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 2.",
            "- Print the Enabling Scaffold for anyone who needs the tally table",
            "  drawn.",
            "- Feedback names the step: You checked your total against the number",
            "  of spins - that is how you knew none were missed.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 6 red  (b) 2 blue, 2 green  (c) 10 spins.",
            "Part 2: (d) 4 + 6 + 5 + 3 + 7 + 5 = 30  (e) 5 most, 4 least",
            "(f) No - each face has the same chance; the results just vary.",
            "Part 3: (g) independent  (h) dependent  (i) independent.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (f) answered yes, it is hot. Ask: did the dice change?",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.34, "A hidden spinner. 10 spins: red 7, blue 3.",
            size=15, bold=True, color=BLACK)
    CD.grid_table(sl, x + 0.10, y + 0.40, [1.40, 1.40, 2.00],
                  [["", "Frequency", "Out of 10"], ["red", "7", "7 out of 10"],
                   ["blue", "3", "3 out of 10"]],
                  row_h=0.36, size=13, head_fill=CHALK,
                  colours={(1, 2): GREEN, (2, 2): GREEN})
    CD._rect(sl, x + 0.20, y + 1.70, 1.10, 1.10, CD.GREY, line=CHALK,
             kind=CD.MSO_SHAPE.OVAL)
    CD._label(sl, x + 0.20, y + 1.70, 1.10, 1.10, "?", 36, color=CD.WHITE)
    textbox(sl, x + 1.50, y + 1.70, w - 1.50, 1.10,
            ["Red is PROBABLY bigger.", "More spins make us surer."],
            size=14, bold=True, color=RED)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, write each result as 'out of'.",
         "Next, compare the frequencies.",
         "Then, estimate what is in the bag or spinner."],
        _ex_extension,
        [
            ("A hidden spinner landed on red 120 out of 200 times and blue 80 out of "
             "200. Which colour probably has more space? Why?",
             "Probably red: 120 out of 200 is more than half."),
            ("A bag of red and blue balls. Draw, put back, 10 times: red 8, blue 2. "
             "Estimate: more red or more blue in the bag?",
             "Probably more red: 8 out of 10 draws."),
            ("A dice has faces 1, 1, 2, 3, 4, 5. Is a 1 more likely than a 5? "
             "Explain.",
             "Yes: 1 is on 2 faces, 5 is on 1 face."),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Frequency can help us guess what we cannot see. 3 heads in 10 tosses",
            "  is 3 out of 10.",
            "- The more often something comes up, the more likely it probably is.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) probably red - 120 out of 200 is more than",
            "half. (k) probably more red - 8 out of 10. (l) yes - two",
            "faces show 1. Level 5 descriptor VC2M5P02 (use frequency to estimate",
            "likelihood; a dice with numbers repeated).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who say it must be exactly 8 red and 2 blue. It is",
            "  an estimate - we only know there is probably more red.",
        ],
        blurb="Level 5: 'out of' frequency",
        worked_heading="Worked example - results as 'out of'",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Chance: Chance Experiments",
    header_notes=[
        "SAY:",
        "- Yesterday we used chance words.",
        "- Today we test chance: we try things lots of times and record what",
        "  happens.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 2 of 4. The frequency table here becomes the",
        "data for the graphs in Session 3.",
        "",
        "MATERIALS: one coin per pair; a 4-colour spinner or a dice per table;",
        "counters and a paper bag for the re-teach.",
        "",
        "TIMING (about 58 of 60 min): Review + Do Now 5, Fluency 8, Launch + Our",
        "Week 7, LI/SC + vocab 5, I Do 5, Hinge 3, I Do + We Do 8, Hinge 3, Your",
        "Turn 11, Exit + Reflect 3. Short of time: skip the Do Now and keep Your",
        "Turn to Parts 1 and 2.",
        "",
        "DECISION POINTS: Hinge 1 (variation), Hinge 2 (independent events),",
        "Exit Ticket.",
    ],
    review_focus="Time: To the Minute and Duration",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Time to the minute.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of time, then a two-item Do Now from yesterday.",
    ],
    reviews=[daily_review, do_now_1],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Toss a Coin",
    launch_materials="A coin for each pair",
    launch_notes=[
        "SAY:",
        "- For the Launch, one coin per pair and a whiteboard.",
        "",
        "DO:",
        "- Hand out the coins before you click on.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 2)),
    intention="We are learning to run chance experiments, record the results and "
              "explain why results change.",
    criteria=["list the outcomes and tally the results.",
              "record results in a frequency table and say how they vary.",
              "tell if an event is independent or dependent."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: scientists and sports coaches test things many",
        "  times before they decide.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (sort and count), in reach for everyone.",
        "The second is VC2M3P02 and VC2M3ST01. The third is VC2M4P01.",
    ],
    word_a="Outcome",
    word_b="Independent",
    mini_a=mini_outcome,
    mini_b=mini_independent,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_outcome,
    vocab_b=vocab_independent,
    explore_title="Chance Experiments",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) for students who need the",
        "  tally table drawn. The Extension is optional paper for early",
        "  finishers. Click the links to open them.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Spins: R R B R G R. Write a frequency table.",
                    "Kim tossed 4 tails in a row. She says the next one will be "
                    "heads for sure. Find the mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: a frequency table - outcome and frequency.",
        "- Question 2: find Kim's mistake and fix it.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: (1) R 4, B 1, G 1 - total 6. (2) The coin cannot remember.",
        "Heads and tails still have the same chance - each toss is",
        "independent.",
        "",
        "SORT THE BOARDS:",
        "- Question 1 wrong: they need the table set-out; Session 3 starts from",
        "  a frequency table, so seat them near you.",
        "- Question 2 wrong: revisit with the Session 4 Do Now (item 2).",
    ],
    reflect_criteria=["I can list outcomes and tally results.",
                      "I can use a frequency table and say how results vary.",
                      "I can tell independent and dependent events apart."],
    reflect_question="Turn and talk: why did our coin results not match? What will "
                     "you check first next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: why did the coin results not all",
        "  match? What will you check first next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: chance results vary, and more trials get closer to what",
        "we expect. Tomorrow we turn tables like these into graphs.",
    ],
)
