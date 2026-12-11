"""
Session 1 - How Likely Is It? (Year 3/4, Term 4 Week 9).

Core: VC2M3P01 - describe events as likely or unlikely and identify some as
certain or impossible, explaining reasoning; VC2M4P01 - order events by their
likelihood ("least likely" to "most likely", and why the order can differ
between students; the 10 red 5 white / 20 each / 25 red 20 white bags).

Floor: VC2M2ST01 - sort events into categories (will / might / won't happen).
Ceiling: VC2M5P01 - list outcomes and decide if they are equally likely.

Hinge 1 checks unlikely is not impossible; Hinge 2 checks comparing bags by
red against white, not by the count of red.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, textbox
import _frac_vis as V
import _cd_vis as CD
from _cd_vis import option_row, ring
from _cd_common import (
    built, hinge, organiser, reteach, review_slide, vocab_card, you_do_extension,
    you_do_parts,
)


# ======================================================================================
# Daily Review - money: change with part-part-whole
# ======================================================================================

def _change(paid, cost):
    def draw(sl, x, y, w, h):
        CD.money_bar(sl, x + 0.05, y + 0.08, w - 0.10, paid, cost)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: How Much Change?",
        "Paid is the whole. Cost and change are the parts. Answer on your whiteboard.",
        [
            {"q": "Pay $5 for a $3 drink.", "a": "$2 change  ($5 - $3)",
             "draw": _change(500, 300)},
            {"q": "Pay $10 for a $6.50 pie.", "a": "$3.50 change",
             "draw": _change(1000, 650)},
            {"q": "Pay $20 for a $12.40 book.", "a": "$7.60 change",
             "draw": _change(2000, 1240)},
            {"q": "Pay $50 for a $35.75 game.", "a": "$14.25 change",
             "draw": _change(5000, 3575)},
        ],
        [
            "SAY:",
            "- Daily Review. Money: how much change?",
            "- What you pay is the whole. The cost is one part. The change is the",
            "  part that is missing, so we subtract - or count up from the cost.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "- Model counting up for question 2: 6.50 to 7 is 50 cents, 7 to 10",
            "  is 3 dollars, so 3 dollars 50.",
            "",
            "CLICK 1 - 2 dollars.",
            "CLICK 2 - 3 dollars 50.",
            "CLICK 3 - 7 dollars 60.",
            "CLICK 4 - 14 dollars 25.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of money (part-part-whole). Question 1 is Level 2 so",
            "everyone starts with a win. Keep it brisk - about 4 minutes.",
            "",
            "WATCH FOR:",
            "- 12.40 from 20 written as 8.60: the student did not rename 1 dollar",
            "  as 100 cents. Count up instead: 12.40 to 13 is 60c, 13 to 20 is $7.",
        ],
        question_size=21,
        answer_size=21,
    )


# ======================================================================================
# Number Fluency - vertical multiplication, 2-digit x 1-digit
# ======================================================================================

HTO = ["H", "T", "O"]
FLUENCY_FOCUS = "Vertical Multiplication: Two Digits by One"

FLUENCY_MODEL = dict(
    title="I Do: 46 × 3",
    icon_name="teacher",
    top=46, bottom=3, rows=1, heads=HTO, x=2.10, y=2.10, scale=1.0,
    step_y=2.10, pitch=1.10,
    prompt="Ones first. Watch the rename.",
    steps=[
        {"hl": [(0, 2), (1, 2)], "put": [(2, 2, "8")], "above": {1: (0, "1")},
         "text": "Ones: 6 x 3 = 18 ones. Write 8 in the ones.",
         "flag": "RENAME: 10 ones = 1 ten. Write the 1 above the tens."},
        {"hl": [(0, 1), (1, 2)], "put": [(2, 1, "3"), (2, 0, "1")],
         "text": "Tens: 4 tens x 3 = 12 tens. Add the renamed 1: 13 tens.",
         "flag": "RENAME: 10 tens = 1 hundred. Write 3 tens, 1 hundred."},
        {"text": "Check: 46 is about 50. 50 x 3 = 150. 138 is close."},
    ],
    answer="46 × 3 = 138",
    note_lines=[
        "SAY:",
        "- Watch me multiply 46 by 3 in columns.",
        "- Ones first. 6 ones times 3 is 18 ones. I write the 8 in the ones.",
        "- 18 ones is 1 ten and 8 ones, so I rename 10 ones as 1 ten and write",
        "  the 1 above the tens.",
        "- Tens. 4 tens times 3 is 12 tens, plus the renamed 1 is 13 tens.",
        "- 13 tens is 1 hundred and 3 tens. 3 in the tens, 1 in the hundreds.",
        "- 138. Check: 50 times 3 is 150, so 138 makes sense.",
        "",
        "THINK ALOUD:",
        "- Is it 10 or more? Then I rename. Did I add the renamed digit AFTER",
        "  multiplying? Yes - multiply first, then add.",
        "",
        "CHECK (mid-model): before click 2 - boards: 4 tens x 3 is how many",
        "tens? Write it... chin it... show me. Expect 12 tens.",
        "",
        "CLICK 1 - the ones, and the rename.",
        "CLICK 2 - the tens, and the second rename.",
        "CLICK 3 - the estimate check.",
        "CLICK 4 - the answer.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 57 × 4",
    icon_name="whiteboard",
    top=57, bottom=4, rows=1, heads=HTO, x=2.10, y=2.10, scale=1.0,
    step_y=2.10, pitch=1.10,
    prompt="Set it out on your whiteboard. Ones first.",
    steps=[
        {"hl": [(0, 2), (1, 2)], "put": [(2, 2, "8")], "above": {1: (0, "2")},
         "text": "Ones: 7 x 4 = 28 ones. Write 8.",
         "flag": "RENAME: 20 ones = 2 tens. Write 2 above the tens."},
        {"hl": [(0, 1), (1, 2)], "put": [(2, 1, "2"), (2, 0, "2")],
         "text": "Tens: 5 x 4 = 20 tens. Add the 2: 22 tens.",
         "flag": "RENAME: 20 tens = 2 hundreds."},
        {"text": "Check: 57 is about 60. 60 x 4 = 240. 228 is close."},
    ],
    answer="57 × 4 = 228",
    note_lines=[
        "SAY:",
        "- Your turn. 57 times 4. Set it out on your whiteboard like mine.",
        "- Ones first, then tens. Show your renamed digit.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards before each click. Look for the small 2",
        "  above the tens.",
        "",
        "CLICK 1 - the ones: 28, write 8, rename 2 tens.",
        "CLICK 2 - the tens: 20 plus 2 is 22 tens.",
        "CLICK 3 - the estimate check.",
        "CLICK 4 - the answer.",
        "",
        "WATCH FOR:",
        "- 208: the student forgot to add the renamed 2 tens.",
        "- 2028: the student wrote 28 in the answer row instead of renaming.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: 2-digit × 1-digit",
    worked=dict(
        top=38, bottom=4, rows=1, heads=HTO, answers={2: 152},
        above={1: (0, "3")},
        caption="38 × 4 = 152",
        hints=["First, ones: 8 x 4 = 32. Write 2, rename 3 tens.",
               "Next, tens: 3 x 4 = 12, add 3 = 15 tens.",
               "Then, write 5 tens and 1 hundred: 152.",
               "Q6 is x 20: magic zero in the ones, then x 2."],
    ),
    questions=[
        ("23 × 3", "69"),
        ("36 × 2", "72"),
        ("48 × 5", "240"),
        ("67 × 4", "268"),
        ("89 × 6", "534"),
        ("34 × 20", "680"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Copy the set-out on the left. Ones first. Show every rename.",
        "- Number 6 is times 20. Put a magic zero in the ones, then times 2.",
        "",
        "DO:",
        "- 5 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Q1 has no rename (a confidence start). Q6 previews tomorrow: 34 x 20 is",
        "34 x 2 x 10, so the magic zero holds the ones place.",
    ],
)


# ======================================================================================
# Launch - will it happen?
# ======================================================================================

LAUNCH_EVENTS = [
    ("The sun will rise tomorrow.", 0),
    ("A cat will drive our bus home.", 2),
    ("It will rain this week.", 1),
    ("You will roll a 6 on a dice.", 1),
]


def launch(prs):
    heads = ["Will happen", "Might happen", "Won't happen"]
    fills = [CD.CHANCE_FILL["certain"], BLUE, CD.CHANCE_FILL["impossible"]]

    def draw(sl):
        for i, (head, fill) in enumerate(zip(heads, fills)):
            x = 0.80 + i * 4.00
            CD._rect(sl, x, 2.20, 3.70, 0.56, fill, line=None,
                     kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE)
            CD._label(sl, x, 2.20, 3.70, 0.56, head, 21, color=CD.WHITE)
            V.panel(sl, x, 2.84, 3.70, 2.86)
        steps = []
        filled = [0, 0, 0]
        for text, col in LAUNCH_EVENTS:
            y = 2.98 + filled[col] * 0.98
            filled[col] += 1
            steps.append(capture(sl, lambda x=0.95 + col * 4.00, y=y, text=text:
                                 CD.card(sl, x, y, 3.40, 0.82, text, size=18)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.80, 5.92, 11.70,
            "\"Might happen\" needs better words: is it likely or unlikely?",
            size=20, h=0.66)))
        return steps

    return built(
        prs, "Will It Happen?", "thumb", draw,
        [
            "SAY:",
            "- I will read an event. Show me with your thumb.",
            "- Thumb up: it will happen. Thumb down: it won't happen.",
            "  Thumb sideways: it might happen.",
            "- The sun will rise tomorrow. Thumbs... show me.",
            "- A cat will drive our bus home. Thumbs... show me.",
            "- It will rain this week. Thumbs... show me.",
            "- You will roll a 6 on a dice. Thumbs... show me.",
            "- Turn and tell: rain and the dice are both might happen. Is one more",
            "  likely than the other? How do you know?",
            "",
            "DO:",
            "- Read each card before you click it into its column.",
            "- After turn and tell, cold call two pairs: I think ... because ...",
            "",
            "CLICK 1 - the sun: will happen.",
            "CLICK 2 - the cat: won't happen.",
            "CLICK 3 - rain this week: might happen.",
            "CLICK 4 - roll a 6: might happen.",
            "CLICK 5 - the big question for today.",
            "",
            "TEACHER NOTES:",
            "Sorting events into categories is the Level 2 floor (VC2M2ST01), so",
            "everyone can join in. Rain this week depends on the season - accept",
            "a reason either way. Today we replace might happen with likely or",
            "unlikely.",
        ],
        prompt="Thumb up: will happen. Sideways: might happen. Down: won't happen.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_certain(sl, cx, top, cw, ch):
    CD.spinner(sl, cx, top + 0.95, 0.72, ["green"], labels=False, pointer=60)
    textbox(sl, cx - 2.10, top + 1.86, 4.20, 0.40, "lands on green every time",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_impossible(sl, cx, top, cw, ch):
    for i, n in enumerate((1, 6)):
        CD.dice(sl, cx - 1.55 + i * 1.10, top + 0.45, 0.85, n)
    textbox(sl, cx + 0.70, top + 0.45, 1.20, 0.85, "7?", size=40, bold=True,
            color=RED, align=PP_ALIGN.CENTER, anchor=CD.MSO_ANCHOR.MIDDLE)
    textbox(sl, cx - 2.10, top + 1.86, 4.20, 0.40, "no dice face shows 7",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Certain. It must happen, every time.",
    "- Impossible. It can never happen.",
    "- Everything else is in between: unlikely or likely.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word so the picture sticks.",
    "",
    "TEACHER NOTES:",
    "Both words come straight from VC2M3P01: identify some events as certain",
    "or impossible. Likely and unlikely are built on the chance line in the",
    "I Do.",
]


def vocab_certain(prs):
    def example(sl, x, y, w, h):
        CD.spinner(sl, x + 2.65, y + 1.30, 1.15, ["blue"], pointer=130, size=18)

    def nonexample(sl, x, y, w, h):
        CD.spinner(sl, x + 2.65, y + 1.30, 1.15, ["blue", "blue", "blue", "red"],
                   pointer=300, size=16)

    return vocab_card(
        prs, "Certain",
        "Certain means it must happen. It will happen every single time.",
        ["The spinner is all blue.", "Landing on blue is certain."],
        ["It could land on red.", "Blue is likely, not certain."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Certain. Say it with me.",
            "- This spinner is all blue. Wherever it stops, it lands on blue. That",
            "  is certain.",
            "- Non-example: this spinner is mostly blue. Blue will happen most of",
            "  the time - but it COULD land on red. So blue is likely, not certain.",
            "",
            "DO:",
            "- Ask: what would make the second spinner certain to land on blue?",
            "  Turn and tell, then cold call. Expect: make the red part blue.",
            "",
            "WATCH FOR:",
            "- Students who say certain for anything that happens a lot.",
        ])


def vocab_impossible(prs):
    def example(sl, x, y, w, h):
        for i in range(6):
            CD.dice(sl, x + 0.40 + i * 0.78, y + 0.55, 0.66, i + 1)
        textbox(sl, x + 0.30, y + 1.50, 4.80, 0.70, "Roll a 7?", size=30,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        for i in range(6):
            CD.dice(sl, x + 0.40 + i * 0.78, y + 0.55, 0.66, i + 1)
        ring(sl, x + 0.40 + 5 * 0.78 + 0.33, y + 0.88, 0.92, 0.92, color=RED)
        textbox(sl, x + 0.30, y + 1.50, 4.80, 0.70, "Roll a 6?", size=30,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Impossible",
        "Impossible means it can never happen, not even once.",
        ["No face has 7 dots.", "Rolling a 7 is impossible."],
        ["A 6 is on the dice, so it CAN", "happen. It is unlikely."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Impossible. Say it with me.",
            "- A dice has 1, 2, 3, 4, 5 and 6. There is no 7. Rolling a 7 can never",
            "  happen. That is impossible.",
            "- Non-example: some people say rolling a 6 is impossible because they",
            "  never get one. But a 6 IS on the dice. It can happen. It is",
            "  unlikely, not impossible.",
            "",
            "DO:",
            "- Ask: what is the difference between unlikely and impossible? Cold",
            "  call: I know ... is not impossible because ...",
            "",
            "WATCH FOR:",
            "- Students who use impossible for anything rare. This is Hinge 1.",
        ])


# ======================================================================================
# I Do - the chance line
# ======================================================================================

LINE_X, LINE_W, LINE_Y = 1.25, 10.85, 4.95


def i_do_1(prs):
    def draw(sl):
        CD.bag(sl, 5.90, 1.95, 1.55, 1.55, [("red", 9), ("blue", 1)],
               ball=0.26, per_row=4)
        textbox(sl, 5.42, 3.52, 2.50, 0.34, "9 red, 1 blue", size=15, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        parts = CD.chance_line(sl, LINE_X, LINE_Y, LINE_W)
        events = [
            ("impossible", "Roll a 7 on a dice"),
            ("certain", "Spin red on an all-red spinner"),
            ("likely", "Pick red from the bag"),
            ("unlikely", "Pick blue from the bag"),
        ]
        steps = [CD.chance_shapes(parts)]
        for word, text in events:
            steps.append(capture(sl, lambda word=word, text=text: CD.drop_card(
                sl, LINE_X, LINE_W, LINE_Y, word, text, card_w=2.30, card_h=0.80,
                size=15)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.80, 6.10, 11.70,
            "Impossible: never.  Certain: every time.  Unlikely or likely: it might.",
            size=19, h=0.62)))
        return steps

    return built(
        prs, "I Do: The Chance Line", "teacher", draw,
        [
            "SAY:",
            "- This is a chance line. At this end, impossible: it can never happen.",
            "  At this end, certain: it must happen.",
            "- In between: unlikely is less than half the time. Likely is more",
            "  than half the time.",
            "- Roll a 7 on a dice. There is no 7, so it is impossible.",
            "- Spin red on an all-red spinner. It must land on red. Certain.",
            "- Pick red from my bag. 9 of the 10 marbles are red. It might not",
            "  happen, but it will most of the time. Likely.",
            "- Pick blue. Only 1 of the 10 is blue. It can happen, but not often.",
            "  Unlikely.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Can it happen at all? If no: impossible.",
            "- Must it happen every time? If yes: certain.",
            "- If it might happen: more or less than half the time?",
            "",
            "CHECK (mid-model): before click 4 - boards: picking red from this",
            "bag. Write the chance word. Write it... chin it... show me.",
            "Expect likely.",
            "",
            "CLICK 1 - the chance line and the four words.",
            "CLICK 2 - roll a 7: impossible.",
            "CLICK 3 - all-red spinner: certain.",
            "CLICK 4 - red from the bag: likely.",
            "CLICK 5 - blue from the bag: unlikely.",
            "CLICK 6 - the rule.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. Hold up a real bag with 9 red and 1 blue counter",
            "if you have one. Point to the five questions on the Our Week slide:",
            "What could happen? How likely is it?",
        ],
        prompt="Can it happen? Must it happen? Or might it happen?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "impossible"), ("B", "unlikely"), ("C", "likely"),
               ("D", "certain")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=0.95, size=24)
        lx, lw, ly = 3.10, 9.10, 4.30

        def picture():
            made = [ring(sl, centres[1][0], centres[1][1], 3.00, 1.18)]
            made += CD.bag(sl, 0.95, 3.40, 1.55, 1.70, [("red", 1), ("blue", 9)],
                           ball=0.26, per_row=4)
            parts = CD.chance_line(sl, lx, ly, lw, size=16, chip_w=1.55,
                                   chip_h=0.44, ends=False)
            made += CD.chance_shapes(parts)
            px = CD.chance_x(lx, lw, "unlikely")
            made.append(CD._line(sl, px, ly - 0.62, px, ly - 0.15, color=RED,
                                 width=3.0, arrow=True))
            made.append(textbox(sl, px - 1.20, ly - 0.98, 2.40, 0.36, "pick red",
                                size=16, bold=True, color=RED,
                                align=PP_ALIGN.CENTER))
            return made

        return [
            capture(sl, picture),
            capture(sl, lambda: V.answer_banner(
                sl, 3.10, 5.06, 9.10, "B: unlikely. Red CAN happen - just 1 in 10.",
                size=21, h=0.52)),
        ]

    return hinge(
        prs, "How likely is it?",
        "A bag has 1 red and 9 blue marbles. You pick one without looking. "
        "Picking red is ...",
        draw,
        "Rare means impossible",
        "A means thinking 1 red marble is too few to ever be picked. But it is in "
        "the bag, so it can happen. Impossible means never.",
        [
            "SAY:",
            "- A bag has 1 red and 9 blue marbles. You pick one without looking.",
            "- How likely is picking red? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option, the bag and the chance line.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know it is unlikely because ...",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        base, _ = CD.grid_table(
            sl, 0.95, 2.25, [3.80, 3.80, 3.80],
            [["Cannot happen", "Might happen", "Must happen"],
             ["Roll a 7 on a dice", "Roll a 6 on a dice", "Tomorrow comes"],
             ["A dog reads a book", "Pick red: 1 red, 9 blue", "Spin blue: all blue"]],
            row_h=0.78, size=19, head_fill=CHALK)
        for i, (word, fill) in enumerate((("impossible", "impossible"),
                                          ("unlikely or likely", "likely"),
                                          ("certain", "certain"))):
            CD._rect(sl, 0.95 + i * 3.80 + 0.40, 4.70, 3.00, 0.56,
                     CD.CHANCE_FILL[fill], line=None,
                     kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE)
            CD._label(sl, 0.95 + i * 3.80 + 0.40, 4.70, 3.00, 0.56, word, 19,
                      color=CD.WHITE)
        V.answer_banner(sl, 0.95, 5.65, 11.40,
                        "If it CAN happen, it is not impossible - even if it is rare.",
                        size=22, h=0.66)

    return reteach(
        prs, "Can It Happen?",
        "First sort: cannot happen, might happen, must happen.",
        draw,
        [
            "SAY:",
            "- Let's sort first. Cannot happen, might happen, must happen.",
            "- Roll a 7: there is no 7. Cannot happen. That is impossible.",
            "- Roll a 6: there IS a 6. It might happen. Not impossible.",
            "- Pick red when there is 1 red marble: it might happen. Unlikely.",
            "- Tomorrow comes every time: must happen. Certain.",
            "",
            "DO:",
            "- Use a real bag with 1 red and 9 blue counters. Pick until red comes",
            "  out. It happens - so it was never impossible.",
            "- Try next on boards: a spinner with 1 small yellow part. Landing on",
            "  yellow? Expect unlikely.",
        ],
    )


# ======================================================================================
# We Do - order the spinners, then order everyday events
# ======================================================================================

SPINNERS = [
    ("P", ["yellow", "yellow", "yellow", "blue"], "likely"),
    ("Q", ["blue", "green", "blue", "green"], "impossible"),
    ("R", ["yellow"], "certain"),
    ("S", ["yellow", "blue", "green", "blue"], "unlikely"),
]


def we_do_1(prs):
    def draw(sl):
        steps = []
        for i, (letter, sectors, word) in enumerate(SPINNERS):
            cx = 1.95 + i * 3.10
            textbox(sl, cx - 1.30, 2.05, 0.60, 0.50, letter, size=28, bold=True,
                    color=BLUE)
            CD.spinner(sl, cx, 3.15, 0.95, sectors, size=13)
            steps.append(capture(sl, lambda cx=cx, word=word: [
                CD._rect(sl, cx - 1.05, 4.30, 2.10, 0.52, CD.CHANCE_FILL[word],
                         line=None, kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                CD._label(sl, cx - 1.05, 4.30, 2.10, 0.52, word, 19,
                          color=CD.WHITE)]))
        order = [steps[1], steps[3], steps[0], steps[2]]
        order.append(capture(sl, lambda: V.answer_banner(
            sl, 1.20, 5.20, 10.90,
            "Least to most likely:  Q,  S,  P,  R", size=28, h=0.70)))
        order.append(capture(sl, lambda: textbox(
            sl, 1.20, 6.05, 10.90, 0.80,
            "More yellow parts = more likely to land on yellow.", size=20,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)))
        return order

    return built(
        prs, "We Do: Order the Spinners", "whiteboard", draw,
        [
            "SAY:",
            "- Four spinners. Which is least likely to land on yellow? Which is",
            "  most likely?",
            "- I will do the first one. Spinner Q has no yellow at all. Landing on",
            "  yellow is impossible. That goes first.",
            "- Your turn: write the chance word for S, P and R on your board.",
            "  Write it... chin it... show me.",
            "- Now write all four letters in order, least to most likely.",
            "  Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher says Q, then students do the rest on boards.",
            "- Cold call after click 4: How do you know P is likely? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... because ... parts are yellow.",
            "",
            "CLICK 1 - Q: impossible (teacher).",
            "BEFORE CLICK 2 - boards: the chance word for S, P and R.",
            "CLICK 2 - S: unlikely, 1 of 4 parts.",
            "CLICK 3 - P: likely, 3 of 4 parts.",
            "CLICK 4 - R: certain, all yellow.",
            "BEFORE CLICK 5 - boards: all four in order.",
            "CLICK 5 - the order.",
            "CLICK 6 - the rule.",
            "",
            "TEACHER NOTES:",
            "Faded example: the teacher does Q, students do the rest. The spinners",
            "start mixed on purpose. Success criterion 3.",
        ],
        prompt="Which spinner is least likely to land on yellow? Which is most likely?",
    )


EVENTS = [
    ("likely", "You will eat fruit today.", 0.0),
    ("impossible", "Our teacher turns into a dinosaur.", 0.0),
    ("unlikely", "You see a kangaroo on the way home.", 0.0),
    ("certain", "You will have a birthday this year.", 0.0),
]


def we_do_2(prs):
    def draw(sl):
        for i, (_, text, _) in enumerate(EVENTS):
            CD.card(sl, 0.70 + i * 3.05, 2.05, 2.85, 0.92, text, size=16)
        parts = CD.chance_line(sl, LINE_X, LINE_Y, LINE_W)
        steps = [CD.chance_shapes(parts)]
        for word, text, offset in (EVENTS[1], EVENTS[2], EVENTS[0], EVENTS[3]):
            steps.append(capture(sl, lambda word=word, text=text, o=offset:
                                 CD.drop_card(sl, LINE_X, LINE_W, LINE_Y, word, text,
                                              card_w=2.45, card_h=0.80, size=14,
                                              offset=o)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.80, 6.10, 11.70,
            "Your order can be different - if you give a reason: I think ... because ...",
            size=18, h=0.62)))
        return steps

    return built(
        prs, "We Do: Order Everyday Events", "turntalk", draw,
        [
            "SAY:",
            "- Four everyday events. Put them in order, least likely to most",
            "  likely, on your board.",
            "- Write it... chin it... show me.",
            "- Turn and tell: is your order the same as your partner's? Why or why",
            "  not?",
            "",
            "DO:",
            "- Scan boards, then reveal one card at a time.",
            "- Cold call: Who has a different place for the kangaroo? Why? A",
            "  student who lives near bushland might say likely - that is fine",
            "  with a reason.",
            "",
            "CLICK 1 - the chance line.",
            "CLICK 2 - teacher turns into a dinosaur: impossible.",
            "CLICK 3 - a kangaroo on the way home: unlikely for most of us.",
            "CLICK 4 - eat fruit today: likely for most of us.",
            "CLICK 5 - a birthday this year: certain.",
            "CLICK 6 - orders can differ, with a reason.",
            "",
            "TEACHER NOTES:",
            "VC2M4P01 elaboration: order familiar events and discuss why the order",
            "might be different for different students. Accept any order that",
            "keeps impossible first and certain last and comes with a reason.",
        ],
        prompt="Order these from least likely to most likely. Will your partner agree?",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

BAGS = [("A", [("red", 10), ("white", 5)]),
        ("B", [("red", 20), ("white", 20)]),
        ("C", [("red", 25), ("white", 20)])]


def hinge_2(prs):
    options = [("A", "10 red, 5 white"), ("B", "20 red, 20 white"),
               ("C", "25 red, 20 white"), ("D", "all the same")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=0.95, size=19)

        def bars():
            made = [ring(sl, centres[0][0], centres[0][1], 3.00, 1.18)]
            for i, (letter, counts) in enumerate(BAGS):
                y = 3.45 + i * 0.52
                made.append(textbox(sl, 0.95, y, 0.50, 0.42, letter, size=20,
                                    bold=True, color=BLUE))
                made += CD.ratio_bar(sl, 1.45, y, 6.20, counts, h=0.42, size=15)
            return made

        return [
            capture(sl, bars),
            capture(sl, lambda: V.answer_banner(
                sl, 7.95, 3.45, 4.45, "A: 2 red for every 1 white", size=20, h=0.62)
                + [textbox(sl, 7.95, 4.12, 4.45, 0.80,
                           ["Red is the biggest part", "of bag A's bar."], size=16,
                           bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Best chance of red?",
        "You pick one ball without looking. Which bag is most likely to give red?",
        draw,
        "Most red balls means most likely",
        "Students who choose C count only the red balls: 25 is the most. But C also "
        "has 20 white. Compare red with white in the same bag. In A, red is double "
        "the white.",
        [
            "SAY:",
            "- Three bags of red and white balls. You pick one without looking.",
            "- Which bag gives you the best chance of red? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct option and the three bars.",
            "CLICK 2 - the answer and why.",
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
            "This is the VC2M4P01 elaboration bag set, word for word. B is equal",
            "red and white; D is a guess. The bars show red as a part of each bag.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        CD.bag(sl, 1.30, 2.25, 2.60, 2.30, [("red", 4), ("white", 1)], ball=0.40,
               per_row=4, label="Bag 1: 4 red, 1 white", size=17)
        CD.bag(sl, 5.10, 2.25, 2.60, 2.30, [("red", 4), ("white", 6)], ball=0.40,
               per_row=4, label="Bag 2: 4 red, 6 white", size=17)
        textbox(sl, 8.40, 2.30, 4.20, 2.40,
                ["Same number of red: 4.",
                 "Bag 1 has only 1 white.",
                 "So red is more likely from Bag 1."],
                size=21, color=BLACK, space_after=10)
        V.answer_banner(sl, 0.95, 5.55, 11.40,
                        "Compare the red with the other balls in the SAME bag.",
                        size=23, h=0.66)

    return reteach(
        prs, "Compare Red With the Rest",
        "Both bags have 4 red balls. Which gives the best chance of red?",
        draw,
        [
            "SAY:",
            "- Both bags have 4 red balls. So counting the red does not help.",
            "- Bag 1 has 4 red and only 1 white. Red is likely.",
            "- Bag 2 has 4 red and 6 white. More white than red. Red is unlikely.",
            "- So we compare red with white in the same bag, not red with red.",
            "",
            "DO:",
            "- Build both bags with counters. Students pick from each 5 times.",
            "- Try next on boards: 3 red and 1 white, or 5 red and 5 white? Which",
            "  is better for red? Expect 3 red and 1 white.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_sort(sl, x, y, w, h):
    CD.card(sl, x + 0.05, y + 0.02, w - 0.10, 0.36, "Roll a 7 on a dice", size=13)
    textbox(sl, x, y + 0.42, w, 0.28, "Can it happen? No.", size=13, bold=True,
            color=CHALK)
    textbox(sl, x, y + 0.68, w, 0.28, "won't happen", size=14, bold=True,
            color=GREEN)


def _ex_word(sl, x, y, w, h):
    CD.spinner(sl, x + 0.48, y + 0.52, 0.46, ["red", "red", "red", "blue"],
               labels=False)
    textbox(sl, x + 1.05, y + 0.06, w - 1.05, 0.30, "Land on red?", size=13,
            bold=True, color=BLACK)
    textbox(sl, x + 1.05, y + 0.36, w - 1.05, 0.30, "3 of 4 parts red.", size=13,
            bold=True, color=CHALK)
    textbox(sl, x + 1.05, y + 0.68, w - 1.05, 0.30, "likely", size=15, bold=True,
            color=GREEN)


def _ex_order(sl, x, y, w, h):
    textbox(sl, x, y + 0.02, w, 0.62,
            ["impossible -> unlikely ->", "likely -> certain"], size=14, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER)
    textbox(sl, x, y + 0.68, w, 0.30, "least likely first", size=13,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


PART = {"ex_h": 1.40, "q_size": 13, "a_size": 13, "a_dy": 0.44, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, read the event.", "Next, can it happen?",
                "Then, write will, might or won't."],
         worked=_ex_sort,
         questions=[("Tomorrow will come after today.", "will happen"),
                    ("A pig will fly to school.", "won't happen"),
                    ("You will roll a 4 on a dice.", "might happen")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, can it happen?", "Next, more or less than half?",
                "Then, write the chance word."],
         worked=_ex_word,
         questions=[("A bag: 8 red, 2 blue. Pick blue?", "unlikely: only 2 of 10"),
                    ("A bag: 8 red, 2 blue. Pick red?", "likely: 8 of 10"),
                    ("Roll a dice. Get 1, 2, 3, 4, 5 or 6?",
                     "certain: every face")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, give each a chance word.", "Next, find the least likely.",
                "Then, write them in order."],
         worked=_ex_order,
         ex_h=1.40,
         questions=[("Order for red: A has 2 of 10 red, B 0 of 10, C 9 of 10.",
                     "B, A, C"),
                    ("Order: dark at midnight, grow 3 m, rain tomorrow.",
                     "grow 3 m, rain, dark"),
                    ("Red: from 3 red 1 blue, or 1 red 3 blue?",
                     "3 red 1 blue: more red")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): How Likely?", YOU_DO_PARTS,
        top_line="Grid book. Write the answer and a reason. Start with Part 1.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every answer needs a reason: I know it is ... because ...",
            "- Part 3 asks for an order. Give each event a chance word first.",
            "",
            "DO:",
            "- 14 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 1.",
            "- Print the Enabling Scaffold for anyone who needs the sorting table",
            "  and chance line drawn.",
            "- Feedback names the step: You checked if it can happen first - that",
            "  is why you knew it was unlikely, not impossible.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) will happen  (b) won't happen  (c) might happen.",
            "Part 2: (d) unlikely  (e) likely  (f) certain.",
            "Part 3: (g) B (impossible), A (unlikely), C (likely).",
            "(h) grow 3 m (impossible), rain tomorrow (likely or unlikely - accept",
            "either with a reason), dark at midnight (certain).",
            "(i) 3 red and 1 blue - red is 3 of the 4 balls.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (d) written as impossible. Ask: are there any blue balls in the bag?",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    for i in range(6):
        CD.dice(sl, x + 0.05 + i * 0.58, y + 0.02, 0.50, i + 1)
    textbox(sl, x, y + 0.58, w, 0.62,
            ["Dice: 6 outcomes. Every face is the", "same, so all are equally likely."],
            size=14, bold=True, color=GREEN)
    CD.spinner(sl, x + 0.75, y + 2.05, 0.70, [("blue", 0.75), ("yellow", 0.25)],
               size=11)
    textbox(sl, x + 1.65, y + 1.45, w - 1.65, 1.30,
            ["2 outcomes: blue, yellow.", "NOT equally likely:",
             "blue is 3 quarters."],
            size=14, bold=True, color=RED)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, list every outcome.",
         "Next, check: are the parts the same size?",
         "Then, say equally likely or not, and why."],
        _ex_extension,
        [
            ("A spinner has 3 equal parts: red, blue, green. List the outcomes. "
             "Are they equally likely?",
             "red, blue, green. Yes - the parts are equal."),
            ("A spinner is half red, a quarter blue and a quarter green. Which "
             "is most likely? Are the outcomes equally likely?",
             "Red. No - red is half, blue and green are a quarter."),
            ("Take one card from a full pack. How many outcomes if you look at the "
             "colour? At the suit? At the exact card?",
             "2 colours, 4 suits, 52 cards"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Equally likely means every outcome has the same chance.",
            "- List the outcomes first. Then check: are the parts the same size?",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "- Have a pack of cards on the table for (l).",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) red, blue, green - equally likely, the parts",
            "are equal. (k) red is most likely; not equally likely. (l) 2 outcomes",
            "for colour, 4 for suit, 52 for the exact card - each set equally",
            "likely. Level 5 descriptor VC2M5P01 (equally likely outcomes).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who say 3 outcomes means each is 1 in 3. Ask: is",
            "  each part the same size?",
        ],
        blurb="Level 5: equally likely",
        worked_heading="Worked example - list, then compare",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Chance: How Likely Is It?",
    header_notes=[
        "SAY:",
        "- This week is all about chance and data.",
        "- Today: how likely is something to happen? We will use four chance",
        "  words.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 1 of 4. The chance words carry into the chance",
        "experiments of Session 2 and the class investigation of Session 4.",
        "",
        "PRIOR KNOWLEDGE: sorting into categories (Level 2). If this feels new to",
        "some students, the re-teach slides start from can it happen at all.",
        "",
        "TIMING (about 58 of 60 min): Review 4, Fluency 7, Launch + Our Week 5,",
        "LI/SC + vocab 5, I Do 5, Hinge 3, We Do x2 8, Hinge 3, Your Turn 14,",
        "Exit + Reflect 4. Short of time: run We Do 2 as a quick turn and tell",
        "and keep Your Turn to Parts 1 and 2.",
        "",
        "DECISION POINTS: Hinge 1 (unlikely is not impossible), Hinge 2 (compare",
        "bags), Exit Ticket.",
    ],
    review_focus="Money: Calculating Change",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Money: working out change.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of money. Keep it brisk - about 4 minutes.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Will It Happen?",
    launch_materials="Whiteboards, a bag of counters",
    launch_notes=[
        "SAY:",
        "- For the Launch, thumbs ready. Then whiteboards.",
        "",
        "DO:",
        "- Have a bag with 9 red and 1 blue counter ready for the I Do.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 1)),
    intention="We are learning to describe how likely events are using chance words.",
    criteria=["sort events into will happen, might happen and won't happen.",
              "use impossible, unlikely, likely and certain, and give a reason.",
              "order events from least likely to most likely."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: games, weather and sport all use chance.",
        "- Now the success criteria. Read each I can statement with me.",
        "- By the end you will check yourself against all three.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (sorting into categories), so it is in",
        "reach for everyone. The second is VC2M3P01. The third is VC2M4P01.",
    ],
    word_a="Certain",
    word_b="Impossible",
    mini_a=mini_certain,
    mini_b=mini_impossible,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_certain,
    vocab_b=vocab_impossible,
    explore_title="How Likely Is It?",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) before the lesson for",
        "  students who need the table and chance line drawn. The Extension is",
        "  optional paper for early finishers. Click the links to open them.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Give a reason.",
    exit_questions=("A bag holds 10 red balls and nothing else. Write the chance "
                    "word: you pick red.",
                    "Jai says rolling a 6 is impossible because he never gets one. "
                    "Find his mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: write the chance word and a reason.",
        "- Question 2: find Jai's mistake and fix it.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: (1) certain - every ball in the bag is red.",
        "(2) A 6 is on the dice, so it can happen. It is unlikely, not",
        "impossible.",
        "",
        "SORT THE BOARDS:",
        "- Question 2 wrong: sit with these students for the Session 2 Do Now -",
        "  its second item is the same error.",
        "- Question 1 wrong (likely): note them; the dice table in Session 2",
        "  lists every outcome.",
    ],
    reflect_criteria=["I can sort events into will, might and won't happen.",
                      "I can use impossible, unlikely, likely and certain.",
                      "I can order events from least to most likely."],
    reflect_question="Turn and talk: which chance word was hardest to choose? What "
                     "will you ask yourself first next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: which chance word was hardest to",
        "  choose? What will you ask yourself first next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: first ask can it happen at all? Tomorrow we test chance by",
        "trying things lots of times.",
    ],
)
