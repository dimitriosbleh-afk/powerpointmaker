"""Week 9, Session 2 - Reading Between the Marks (Year 3/4).

Source lesson 3, given a whole session: value one small space, count on from the
labelled line below, and read a halfway level.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, clock_face, icon,
    number_line, step_chip, textbox, vocab_card,
)
import _cap_vis as V
from _cap_common import built, hinge, reteach

SESSION = 2


# ======================================================================================
# Daily Review - elapsed time, am and pm
# ======================================================================================

def _elapsed(prs, title, prompt, icon_name, start, finish, start_label,
             finish_label, stops, jumps, answer, note_lines, step_one, step_two):

    def draw(sl):
        clock_face(sl, 2.30, 3.15, 1.05, start[0], start[1], marks="fives")
        textbox(sl, 1.30, 4.42, 2.00, 0.34, start_label, size=15, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 3.70, 2.95, 0.80, 0.44, "to", size=20, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        clock_face(sl, 5.90, 3.15, 1.05, finish[0], finish[1], marks="fives")
        textbox(sl, 4.90, 4.42, 2.00, 0.34, finish_label, size=15, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        line = number_line(sl, 1.70, 5.95, 5.60, stops, jumps=jumps)
        return [
            capture(sl, lambda: (
                step_chip(sl, 8.10, 2.30, "Step 1"),
                textbox(sl, 9.60, 2.37, 3.00, 0.80, step_one, size=19,
                        color=BLACK),
            )) + line["jumps"][0],
            capture(sl, lambda: (
                step_chip(sl, 8.10, 3.35, "Step 2"),
                textbox(sl, 9.60, 3.42, 3.00, 0.80, step_two, size=19,
                        color=BLACK),
            )) + line["jumps"][1],
            capture(sl, lambda: V.answer_banner(sl, 8.10, 4.60, 4.40, answer,
                                                size=26)),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def dr_model(prs):
    return _elapsed(
        prs, "Daily Review: how much time passes?",
        "Count ON from the start time. Whole hours first, then the minutes.",
        "teacher", (9, 0), (11, 15), "start  9:00 am", "finish  11:15 am",
        ["9:00", "11:00", "11:15"], [(0, 1, "2 hours"), (1, 2, "15 min")],
        "2 hours 15 minutes",
        [
            "SAY:",
            "- Daily Review. Working out how much time passes between two times.",
            "- Watch me. We start at nine in the morning and finish at quarter",
            "  past eleven.",
            "- I count ON. Big jumps first: nine to eleven is two whole hours.",
            "- Then the minutes: eleven to quarter past is fifteen minutes.",
            "- Two hours and fifteen minutes.",
            "",
            "DO:",
            "- Trace the two jumps along the number line as they appear.",
            "",
            "CLICK 1 - the whole hours.",
            "CLICK 2 - the minutes.",
            "CLICK 3 - the total.",
            "",
            "TEACHER NOTES:",
            "Counting on beats subtracting. Whole hours first every time - that",
            "keeps the jumps tidy.",
        ],
        "Whole hours first: 9:00 to 11:00 is 2 hours.",
        "Then the minutes: 11:00 to 11:15 is 15 minutes.")


def dr_turn_a(prs):
    return _elapsed(
        prs, "Your turn: how much time passes?",
        "Count on. Write the answer on your whiteboard.", "whiteboard",
        (3, 20), (4, 0), "start  3:20 pm", "finish  4:00 pm",
        ["3:20", "3:30", "4:00"], [(0, 1, "10 min"), (1, 2, "30 min")],
        "40 minutes",
        [
            "SAY:",
            "- Your turn on your whiteboard. Twenty past three to four o'clock.",
            "- There are no whole hours in this one, so count the minutes.",
            "",
            "DO:",
            "- 45 seconds, then chin it. Scan the room before you click.",
            "",
            "CLICK 1 - up to the next tidy time.",
            "CLICK 2 - the rest of the minutes.",
            "CLICK 3 - the total.",
            "",
            "WATCH FOR:",
            "- Boards showing 1 hour 40. There is no whole hour here - the finish",
            "  time is still in the same hour block.",
        ],
        "Jump to the next tidy time: 3:20 to 3:30 is 10 minutes.",
        "Then 3:30 to 4:00 is 30 more minutes.")


def dr_turn_b(prs):
    return _elapsed(
        prs, "Your turn: across midday",
        "Careful - this one crosses from am into pm.", "whiteboard",
        (10, 30), (12, 0), "start  10:30 am", "finish  12:00 pm",
        ["10:30", "11:00", "12:00"], [(0, 1, "30 min"), (1, 2, "1 hour")],
        "1 hour 30 minutes",
        [
            "SAY:",
            "- One more, and this one crosses midday.",
            "- Half past ten in the morning to twelve o'clock.",
            "- Twelve in the middle of the day is 12 pm - midday.",
            "",
            "DO:",
            "- 45 seconds, then chin it.",
            "",
            "CLICK 1 - up to the next o'clock.",
            "CLICK 2 - the whole hour.",
            "CLICK 3 - the total.",
            "",
            "WATCH FOR:",
            "- Students who get stuck at the am/pm change. The clock does not",
            "  reset - keep counting on.",
        ],
        "Jump to the next o'clock: 10:30 to 11:00 is 30 minutes.",
        "Then 11:00 to 12:00 is one whole hour.")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 936 ÷ 7",
    icon_name="teacher",
    divisor="7",
    digits=["9", "3", "6"],
    quotient=["1", "3", "3"],
    steps=[
        dict(q=(0, "1"),
             text="9 hundreds divided by 7 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="Rename them into the tens column. 20 tens and 3 tens is 23 tens."),
        dict(q=(1, "3"),
             text="23 tens divided by 7 is 3 tens. 2 tens are left over."),
        dict(rn=(2, "2"), flag="2 tens become 20 ones",
             text="Rename them into the ones column. 20 ones and 6 ones is 26 ones."),
        dict(q=(2, "3"), rem=(3, "5"),
             text="26 ones divided by 7 is 3 ones, with 5 ones left over."),
    ],
    answer="936 ÷ 7 = 133 r 5",
    check="Check: 133 x 7 = 931, and 931 + 5 = 936",
    note_lines=[
        "SAY:",
        "- Watch me. 936 shared into 7 equal groups.",
        "- Same routine as yesterday. H, T, O over the dividend, start on the left.",
        "- Whatever is left over gets RENAMED into the next column.",
        "",
        "CLICK 1 - 9 hundreds divided by 7 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so tens holds 23.",
        "CLICK 3 - 23 tens divided by 7 is 3 tens, 2 tens left.",
        "CLICK 4 - rename 2 tens as 20 ones, so ones holds 26.",
        "CLICK 5 - 26 ones divided by 7 is 3 ones, remainder 5.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. Keep the pace brisk - this is automaticity work,",
        "not new teaching.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 608 ÷ 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["6", "0", "8"],
    quotient=["1", "5", "2"],
    steps=[
        dict(q=(0, "1"),
             text="6 hundreds divided by 4 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="There were no tens to start with, so the tens column now holds "
                  "20."),
        dict(q=(1, "5"), text="20 tens divided by 4 is 5 tens. Nothing left over."),
        dict(q=(2, "2"), text="8 ones divided by 4 is 2 ones. Nothing left over."),
    ],
    answer="608 ÷ 4 = 152",
    check="Check: 152 x 4 = 608",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 608 shared into 4 equal groups.",
        "- Look at the tens column before you start. There is a zero sitting there.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click.",
        "",
        "CLICK 1 - 6 hundreds divided by 4 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens. The empty column now holds 20.",
        "CLICK 3 - 20 tens divided by 4 is 5 tens, nothing left.",
        "CLICK 4 - 8 ones divided by 4 is 2 ones, nothing left.",
        "CLICK 5 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "The zero in the dividend is the teaching point. A zero does not mean skip",
        "the column - it means the column starts empty, and the rename fills it.",
        "",
        "WATCH FOR:",
        "- Boards showing 12 or 17. The tens column was skipped rather than",
        "  renamed into.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="7",
        digits=["9", "3", "6"],
        quotient=["1", "3", "3"],
        renames={1: "2", 2: "2"},
        remainder="5",
        answer="936 ÷ 7 = 133 r 5",
        hints=["9 hundreds divided by 7 is 1 hundred, 2 left over.",
               "Rename 2 hundreds as 20 tens, so tens holds 23.",
               "Rename 2 tens as 20 ones, so ones holds 26."],
    ),
    questions=[
        ("369 ÷ 3", "123"),
        ("852 ÷ 6", "142"),
        ("945 ÷ 7", "135"),
        ("617 ÷ 5", "123 r 2"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- Copy the set-out from the worked example on the left, headers and all.",
        "",
        "DO:",
        "- 6 minutes. Circulate and check the renamed digits are being written.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Question 1 needs no renaming. Questions 2 to 4 do.",
        "- Question 4 is the only one with a remainder.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    x, y, w, h = 2.60, 2.20, 1.70, 4.10

    def draw(sl):
        parts = V.jug(sl, x, y, w, h, 1000, 200, minor=2, level=300, unit="mL",
                      pointer=True)
        return [
            parts["water"] + parts["pointer"],
            capture(sl, lambda: textbox(
                sl, 6.60, 2.60, 6.00, 0.80,
                "The water is NOT on a labelled line. It sits between 200 and 400.",
                size=22, bold=True, color=RED)),
            capture(sl, lambda: textbox(
                sl, 6.60, 3.70, 6.00, 0.80,
                "So we cannot just read a number off the jug. How much is in it?",
                size=22, color=BLACK)),
            capture(sl, lambda: V.rule_banner(
                sl, 6.60, 5.00, 6.00,
                "Real readings usually land between the marks.", size=20)),
        ]

    return built(prs, "The water is between the marks!", "whiteboard", draw, [
        "SAY:",
        "- Look at this jug. The water is NOT sitting on a labelled line.",
        "- It has landed somewhere between 200 and 400.",
        "- What could the capacity be? Write your best read on your whiteboard.",
        "",
        "DO:",
        "- Take guesses, but do NOT confirm an answer yet. We work it out in the",
        "  I Do.",
        "",
        "CLICK 1 - the water level.",
        "CLICK 2 - it is between two labels.",
        "CLICK 3 - the problem this creates.",
        "CLICK 4 - why this matters.",
        "",
        "WATCH FOR:",
        "- Students who notice the small line in the middle and start using it.",
        "  That is exactly the move today's lesson teaches.",
    ], prompt="Write your best read on your whiteboard.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_interval(sl, cx, cy, cw, ch):
    V.jug(sl, cx - 1.35, cy + 0.20, 1.05, 2.05, 400, 200, minor=2, unit=None,
          label_size=11, handle=False)
    V.jug_brace(sl, cx - 1.35, cy + 0.20, 1.05, 2.05, 0, 400, 0, 100, "100 mL",
                size=13)
    textbox(sl, cx - 2.00, cy + 2.32, 4.00, 0.34, "one small space on the scale",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_halfway(sl, cx, cy, cw, ch):
    V.jug(sl, cx - 1.35, cy + 0.20, 1.05, 2.05, 400, 200, minor=2, level=300,
          unit=None, label_size=11, handle=False, pointer=True)
    textbox(sl, cx + 0.62, V.jug_y(cy + 0.20, 2.05, 0, 400, 300) - 0.17, 1.70,
            0.34, "300 mL", size=15, bold=True, color=RED,
            anchor=MSO_ANCHOR.MIDDLE)
    textbox(sl, cx - 2.00, cy + 2.32, 4.00, 0.34, "exactly between two marks",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words for today.",
    "- An interval is one small space on the scale. It has a value.",
    "- Halfway means exactly between two marks.",
    "- Our first job on any jug is to work out what one small space is worth.",
    "",
    "DO:",
    "- Point to one small space, then to a halfway line, as you say each word.",
    "- Choral response on each word, twice.",
]


def vocab_interval(prs):
    def example(sl, x, y):
        V.jug(sl, x + 0.65, y + 0.06, 1.00, 1.95, 400, 200, minor=2, unit=None,
              label_size=10, handle=False)
        V.jug_brace(sl, x + 0.65, y + 0.06, 1.00, 1.95, 0, 400, 0, 100, "100 mL",
                    size=12)
        textbox(sl, x + 3.40, y + 0.55, 1.80, 1.00,
                "Two small spaces share the 200, so each one is 100 mL.",
                size=15, color=BLACK)
        textbox(sl, x + 0.20, y + 2.06, 4.90, 0.34,
                "One small space has a value.", size=16, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.jug(sl, x + 0.65, y + 0.06, 1.00, 1.95, 400, 200, minor=2, unit=None,
              label_size=10, handle=False)
        V.ring(sl, x + 0.90, V.jug_y(y + 0.06, 1.95, 0, 400, 100), 0.62, 0.32)
        textbox(sl, x + 3.40, y + 0.55, 1.80, 1.00,
                "A single line is a mark. The space between two marks is the "
                "interval.", size=15, color=RED)
        textbox(sl, x + 0.20, y + 2.06, 4.90, 0.34,
                "One LINE is not an interval.", size=16, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Interval",
        "One small space on the scale. Every space on a jug is the same size.",
        ["From 200 to 300 is one", "interval, worth 100 mL."],
        ["A mark is a line.", "An interval is the space between."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Interval. Say it with me.",
            "- An interval is one small space on the scale.",
            "- On this jug the big jump from 0 to 200 is split into two small",
            "  spaces, so each one is worth 100 millilitres.",
            "- The first job on any jug is: what is one small space worth?",
            "",
            "DO:",
            "- Point to one whole space, then to a single line, so the difference",
            "  is obvious.",
            "",
            "WATCH FOR:",
            "- Students who count lines instead of spaces. That is today's first",
            "  hinge.",
        ])


def vocab_halfway(prs):
    def example(sl, x, y):
        V.jug(sl, x + 0.65, y + 0.06, 1.00, 1.95, 400, 200, minor=2, level=300,
              unit=None, label_size=10, handle=False, pointer=True)
        textbox(sl, x + 2.75, V.jug_y(y + 0.06, 1.95, 0, 400, 300) - 0.18, 2.40,
                0.36, "300 mL", size=18, bold=True, color=GREEN,
                anchor=MSO_ANCHOR.MIDDLE)
        textbox(sl, x + 0.20, y + 2.06, 4.90, 0.34,
                "Halfway between 200 and 400.", size=16, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.jug(sl, x + 0.65, y + 0.06, 1.00, 1.95, 400, 200, minor=2, level=300,
              unit=None, label_size=10, handle=False, pointer=True)
        textbox(sl, x + 2.75, V.jug_y(y + 0.06, 1.95, 0, 400, 300) - 0.18, 2.40,
                0.36, "204 mL", size=18, bold=True, color=RED,
                anchor=MSO_ANCHOR.MIDDLE)
        textbox(sl, x + 0.20, y + 2.06, 4.90, 0.34,
                "The line is not worth 1. It is worth 100.", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Halfway",
        "Exactly between two marks. On this jug, halfway is one small space up.",
        ["Halfway between 200 and 400", "is 300 mL."],
        ["Counting the line as 1", "gives 204 - far too small."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Halfway. Say it with me.",
            "- Halfway means exactly between two marks.",
            "- Halfway between 200 and 400 is 300 millilitres.",
            "- Careful: that middle line is not worth one. It is worth one whole",
            "  small space, which is 100 millilitres.",
            "",
            "DO:",
            "- Point to the two labels either side, then to the line between.",
            "",
            "WATCH FOR:",
            "- Students who write 204. They have counted the line as 1.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    x, y, w, h = 8.90, 2.10, 1.60, 4.15

    def draw(sl):
        V.jug(sl, x, y, w, h, 1000, 200, minor=2, unit="mL", label_size=12)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.25, "Step 1"),
                textbox(sl, 2.45, 2.32, 3.90, 0.80,
                        "Take one big jump: 0 up to 200.", size=19, color=BLACK),
                V.jug_brace(sl, x, y, w, h, 0, 1000, 0, 200, "one big jump",
                            color=BLUE, size=13, label_pos="top"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.30, "Step 2"),
                textbox(sl, 2.45, 3.37, 3.90, 0.80,
                        "There is one small line in the middle, so the jump is "
                        "split into 2 spaces.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.45, "Step 3"),
                textbox(sl, 2.45, 4.52, 3.90, 0.80,
                        "Share the 200 between the 2 spaces.", size=19,
                        color=BLACK),
                V.share_sentence(sl, 0.95, 5.42, 5.60,
                                 "200 mL  shared by 2 spaces  =  100 mL"),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.95, 5.60,
                                "One small space = 100 mL", size=26),
                V.jug_brace(sl, x, y, w, h, 0, 1000, 0, 100, "100 mL", size=14),
            )),
        ]

    return built(prs, "Watch me: what is one small space worth?", "teacher",
                 draw, [
                     "SAY:",
                     "- The water landed between the marks, so before I read",
                     "  anything I work out what one small space is worth.",
                     "- Take one big jump on the scale: zero up to two hundred.",
                     "- Now count the small spaces inside it. There is one line in",
                     "  the middle, so the jump is split into TWO spaces.",
                     "- Share the two hundred between those two spaces. Two",
                     "  hundred shared by two is one hundred.",
                     "- So one small space is worth 100 millilitres.",
                     "",
                     "DO:",
                     "- Trace one big jump with your finger, then point to the",
                     "  middle line and count the two spaces out loud.",
                     "- Write 200 divided by 2 equals 100 on the board.",
                     "",
                     "CLICK 1 - one big jump.",
                     "CLICK 2 - how many spaces it is split into.",
                     "CLICK 3 - sharing the jump between them.",
                     "CLICK 4 - the value of one small space.",
                     "",
                     "MISCONCEPTION:",
                     "Students count the small LINES rather than the SPACES, or",
                     "assume every line is worth 1. Count spaces, then share.",
                 ], prompt="Before you read anything: what is one small space worth?")


def i_do_2(prs):
    x, y, w, h = 8.90, 2.10, 1.60, 4.15

    def draw(sl):
        parts = V.jug(sl, x, y, w, h, 1000, 200, minor=2, level=300, unit="mL",
                      label_size=12, pointer=True)
        counts = V.jug_count(sl, x, y, w, h, 0, 1000, [300])
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.25, "Step 1"),
                textbox(sl, 2.45, 2.32, 3.90, 0.80,
                        "One small space is 100 mL. We worked that out already.",
                        size=19, color=BLACK),
                V.jug_brace(sl, x, y, w, h, 0, 1000, 0, 100, "100 mL", size=13),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.30, "Step 2"),
                textbox(sl, 2.45, 3.37, 3.90, 0.80,
                        "Start at the LABEL below the water: 200.", size=19,
                        color=BLACK),
            )) + parts["water"] + parts["pointer"],
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.35, "Step 3"),
                textbox(sl, 2.45, 4.42, 3.90, 0.80,
                        "Count on one small space: 200 and 100 more.", size=19,
                        color=BLACK),
            )) + counts[0],
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.40, 5.60, "300 mL", size=32),
                V.rule_banner(sl, 0.95, 6.25, 5.60,
                              "Start at the label BELOW, then count on.",
                              size=19),
            )),
        ]

    return built(prs, "Watch me: count on from the label", "teacher", draw, [
        "SAY:",
        "- Now I can read it. One small space is 100 millilitres.",
        "- I start at the labelled line BELOW the water, not the one above.",
        "- That is 200.",
        "- Then I count on one small space: two hundred, and one hundred more.",
        "- Three hundred millilitres.",
        "",
        "DO:",
        "- Put your finger on the 200 label, then step it up one space and say",
        "  the new number.",
        "",
        "CLICK 1 - the value of one small space.",
        "CLICK 2 - start at the label below the water.",
        "CLICK 3 - count on.",
        "CLICK 4 - the reading, and the rule.",
        "",
        "MISCONCEPTION:",
        "Students look for a number and grab the nearest big one - so this reads",
        "as 200 or 400. Starting at the label BELOW and counting up fixes it.",
    ], prompt="One small space is 100 mL. Now where do we start counting?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    x, y, w, h = 2.20, 2.15, 1.50, 3.05

    def draw(sl):
        V.jug(sl, x, y, w, h, 1000, 200, minor=2, level=500, unit="mL",
              label_size=11, pointer=True)
        return [
            capture(sl, lambda: V.jug_brace(
                sl, x, y, w, h, 0, 1000, 400, 500, "one space = 100 mL",
                size=13)),
            capture(sl, lambda: (
                textbox(sl, 7.40, 2.60, 5.10, 0.80,
                        "Start at the label BELOW the water: 400.", size=20,
                        color=BLACK),
                textbox(sl, 7.40, 3.50, 5.10, 0.80,
                        "Count on one small space: 400 and 100 more.", size=20,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 7.40, 4.40, 4.30, "500 mL", size=30),
                icon(sl, "tick", 11.90, 4.38, 0.72),
            )),
        ]

    return hinge(
        prs,
        "Read the jug. What does it say?",
        "Each small space is 100 mL. The water is halfway between 400 and 600.",
        draw,
        "Reading the nearest big number instead of counting on",
        "Students scan the jug for a number, find 400 or 600 next to the water, "
        "and write that down - because on every jug so far the water sat on a "
        "label. When it does not, the eye still hunts for a printed number. Fix "
        "it with the routine: start at the label BELOW the water, then count on "
        "in small spaces until you reach it.",
        [
            "SAY:",
            "- Whiteboards up. Each small space on this jug is 100 millilitres.",
            "- The water is halfway between 400 and 600.",
            "- Write the capacity with its unit.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - the value of one small space.",
            "CLICK 2 - start below, then count on.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 500 mL. Move to the We Do.",
            "PIVOT if boards show 400 or 600 - the nearest label is being read.",
            "Use the optional re-teach slide that follows, then re-check.",
        ])


def reteach_1(prs):
    x, y, w, h = 2.60, 2.20, 1.50, 4.00

    def draw(sl):
        V.jug(sl, x, y, w, h, 1000, 200, minor=2, level=500, unit="mL",
              label_size=12, pointer=True)
        for group in V.jug_count(sl, x, y, w, h, 0, 1000,
                                 [100, 200, 300, 400, 500]):
            pass
        textbox(sl, 7.00, 2.50, 5.40, 1.10,
                "Touch every line going up, and whisper the number as you go.",
                size=20, color=BLACK)
        textbox(sl, 7.00, 3.60, 5.40, 0.50,
                "100 ... 200 ... 300 ... 400 ... 500.", size=24, bold=True,
                color=BLUE)
        textbox(sl, 7.00, 4.25, 5.40, 0.50, "Stop on the water line.", size=20,
                color=BLACK)
        V.rule_banner(sl, 7.00, 5.00, 5.40,
                      "The number you say is the capacity.", size=20)
        textbox(sl, 0.95, 6.45, 11.40, 0.42,
                "Re-check together: whisper-count to the line just above 600. "
                "What is it?", size=20, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)

    return reteach(prs, "Whisper-count every line",
                   "Do not hunt for a number. Count every line from the bottom.",
                   draw, [
                       "SAY:",
                       "- Another way in. Forget the printed numbers for a moment.",
                       "- Put your finger at zero and touch every line going up.",
                       "- Whisper the number each time: one hundred, two hundred,",
                       "  three hundred, four hundred, five hundred.",
                       "- Stop on the water line. The number you say is the",
                       "  capacity.",
                       "",
                       "DO:",
                       "- Do it together, out loud, with fingers on the screen.",
                       "- Re-check before you move on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    ay, w, h = 2.25, 1.45, 3.30
    ax, bx = 2.10, 7.40

    def draw(sl):
        V.jug(sl, ax, ay, w, h, 1000, 200, minor=2, level=700, unit="mL",
              label_size=11, pointer=True)
        textbox(sl, ax - 1.30, ay + h + 0.44, w + 2.60, 0.34,
                "Done for you: 700 mL", size=17, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)
        parts = V.jug(sl, bx, ay, w, h, 1000, 200, minor=2, level=900, unit="mL",
                      label_size=11, pointer=True)
        textbox(sl, bx - 1.30, ay + h + 0.44, w + 2.60, 0.34, "Your turn",
                size=17, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                step_chip(sl, 4.55, 2.35, "Step 1"),
                textbox(sl, 4.55, 3.00, 2.35, 0.80,
                        "One small space = 100 mL.", size=18, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 4.55, 3.95, "Step 2"),
                textbox(sl, 4.55, 4.60, 2.35, 0.90,
                        "Start at 800, then count on one space.", size=18,
                        color=BLACK),
            )) + parts["water"] + parts["pointer"],
            capture(sl, lambda: V.answer_banner(
                sl, 9.90, 3.90, 2.90, "900 mL", size=28)),
        ]

    return built(prs, "Together: read between the marks", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. The first jug is done - one small space is 100, and",
        "  the water reads 700 millilitres.",
        "- Now the second jug. Same two jobs.",
        "- What is one small space worth? Then start at the label below and count",
        "  on.",
        "",
        "DO:",
        "- 90 seconds with a partner, then cold call two pairs.",
        "- Ask for the space value first, then the reading.",
        "",
        "CLICK 1 - one small space is 100 mL.",
        "CLICK 2 - start at the label below and count on.",
        "CLICK 3 - the reading.",
        "",
        "WATCH FOR:",
        "- Pairs who say the space value before reading. That is the habit.",
    ], prompt="With your partner: what is one small space, and what does it read?",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    x, y, w, h = 2.20, 2.15, 1.50, 3.05

    def draw(sl):
        V.jug(sl, x, y, w, h, 1000, 500, minor=5, level=700, unit="mL",
              label_size=12, pointer=True)
        for index, (label, text) in enumerate((("A", "700 mL"), ("B", "502 mL"))):
            ox = 7.30 + index * 2.70
            V.option_card(sl, ox, 2.20, 2.40, 0.95, label)
            textbox(sl, ox + 0.68, 2.33, 1.60, 0.70, text, size=24, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        return [
            capture(sl, lambda: (
                V.jug_brace(sl, x, y, w, h, 0, 1000, 0, 100, "one space", size=12),
                textbox(sl, 7.30, 3.45, 5.20, 0.80,
                        "This jug has FIVE small spaces in each big jump, not two.",
                        size=19, color=BLACK),
            )),
            capture(sl, lambda: V.share_sentence(
                sl, 7.30, 4.20, 5.20, "500 mL shared by 5 spaces = 100 mL")),
            capture(sl, lambda: (
                V.answer_banner(sl, 7.30, 2.20, 2.40, "700 mL", size=22, h=0.95),
                icon(sl, "tick", 8.25, 4.72, 0.60),
            )),
        ]

    return hinge(
        prs,
        "Read this jug: 700 mL or 502 mL?",
        "Count the small spaces in one big jump before you decide.",
        draw,
        "Counting each small line as 1",
        "The water sits two small lines above 500, so students who treat every "
        "line as worth 1 read 502. The number of spaces changes from jug to jug - "
        "this one has five in a big jump, not two - so the value of a space has "
        "to be worked out fresh every time. Five spaces share 500 mL, so each is "
        "100 mL, and two of them past 500 is 700 mL.",
        [
            "SAY:",
            "- Hinge question. Careful - this jug is marked differently.",
            "- The labels only go up in 500 this time, and there are more small",
            "  lines in between.",
            "- Does it read 700 millilitres or 502 millilitres?",
            "",
            "DO:",
            "- 15 seconds thinking time, then show me boards.",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - how many spaces are in one big jump.",
            "CLICK 2 - sharing the jump between them.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more show A. Move to the You Do.",
            "PIVOT if B is common - the lines are being counted as ones. Use the",
            "optional re-teach slide that follows, then re-check on a jug with",
            "four spaces in a big jump.",
        ],
        icon_name="thumb")


def reteach_2(prs):
    x, y, w, h = 2.60, 2.20, 1.50, 4.00

    def draw(sl):
        V.jug(sl, x, y, w, h, 1000, 500, minor=5, unit="mL", label_size=12)
        for index in range(5):
            V.jug_brace(sl, x, y, w, h, 0, 1000, index * 100, (index + 1) * 100,
                        str(index + 1), size=12, reach=0.18)
        textbox(sl, 7.00, 2.50, 5.40, 0.90,
                "Count the SPACES in one big jump. This jug has five.", size=20,
                color=BLACK)
        V.share_sentence(sl, 7.00, 3.50, 5.40,
                         "500  shared by  5 spaces  =  100", size=24)
        textbox(sl, 7.00, 4.20, 5.40, 0.90,
                "Now every small space is worth 100 mL, and you can count on.",
                size=20, color=BLACK)
        V.rule_banner(sl, 7.00, 5.20, 5.40,
                      "Count spaces. Share. Then count on.", size=20)
        textbox(sl, 0.95, 6.45, 11.40, 0.42,
                "Re-check together: a jug has 4 spaces between 0 and 400. What is "
                "one space worth?", size=20, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)

    return reteach(prs, "Share the big jump",
                   "The number of spaces changes. Work it out every time.",
                   draw, [
                       "SAY:",
                       "- Every jug is marked differently, so never assume.",
                       "- Count the SPACES inside one big jump. On this jug there",
                       "  are five.",
                       "- Now share the big jump between them: five hundred shared",
                       "  by five is one hundred.",
                       "- Every small space is worth 100 millilitres.",
                       "",
                       "DO:",
                       "- Count the five braces out loud with the class.",
                       "- Re-check with the four-space jug before you move on.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "What does this jug read?", size=19,
            bold=True, color=BLACK)
    V.jug(sl, x + 1.55, y + 0.46, 1.05, 2.20, 1000, 200, minor=2, level=300,
          label_size=10, handle=False, pointer=True)
    textbox(sl, x + 0.25, y + 2.82, 4.45, 0.32,
            "1. Count the spaces in one jump: 2.", size=14, color=RED,
            align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 3.16, 4.45, 0.32,
            "2. Share: 200 by 2 = 100 mL.", size=14, color=RED,
            align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 3.50, 4.45, 0.32,
            "3. Start at 200, count on 100.", size=14, color=RED,
            align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.85, y + 3.88, 3.25, "300 mL", size=22, h=0.54)


YOU_DO = dict(
    you_do_title="Your turn: reading between the marks",
    you_do_steps=["First: count the spaces in one jump.",
                  "Next: share to find one space.",
                  "Then: start below and count on."],
    you_do_columns=[
        ("mild", "Mild", ["Spaces counted", "Read 4 jugs"],
         "Enabling Scaffold - the counting on is started."),
        ("warm", "Warm", ["One space = ? x3", "Read 5 jugs", "Halfway"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Spaces of 250 mL", "Explain the method"],
         "Extension - finer scales and reasoning."),
    ],
    you_do_callout="Count the SPACES. Share. Then count on.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Work out what one small space is worth BEFORE you read any jug.",
        "- Write it down. Do not do it in your head.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you",
        "  and count the spaces aloud on the first jug together.",
        "- Circulate and check the space value is written before the reading.",
        "",
        "WATCH FOR:",
        "- Readings that jump straight to a number. Ask: what is one space worth?",
    ],
)


SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Capacity: Reading Between the Marks",
    header_notes=[
        "SAY:",
        "- Yesterday the water sat right on a labelled line. Today it lands in",
        "  between.",
        "- We learn to work out what the small spaces are worth.",
        "",
        "TEACHER NOTES:",
        "Week 9 Session 2 of 3. This is the hardest skill in the unit and it has",
        "a whole session to itself - the same skill was the largest gap in the",
        "parallel Mass unit.",
        "The key move is counting SPACES rather than lines, then sharing the big",
        "jump between them. Everything else follows from that. Model it slowly,",
        "twice.",
    ],
    review_focus="Elapsed Time, am and pm",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Working out how much time passes.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier this term. Counting on beats subtracting:",
        "whole hours first, then the minutes.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Between the Marks",
    launch_materials="One measuring jug with water partly filled, for a demo",
    launch_notes=[
        "SAY:",
        "- For the Launch you just need your whiteboard.",
        "",
        "DO:",
        "- If you have a jug, pour water in so it deliberately lands between two",
        "  marks. Real readings almost never sit on a label.",
        "- Print the practice sheet and the scaffold before the lesson.",
    ],
    launch=launch,
    intention="We are learning to read capacity when the water is between the "
              "marks.",
    criteria=["I can work out the value of one small space on the scale.",
              "I can read a level that sits between two labelled marks.",
              "I can read a halfway level and write it correctly."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is today's make-or-break move and the one the second",
        "hinge checks. The second is the reading itself. The third is the halfway",
        "case the first hinge checks.",
    ],
    word_a="Interval",
    word_b="Halfway",
    mini_a=mini_interval,
    mini_b=mini_halfway,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_interval,
    vocab_b=vocab_halfway,
    explore_title="Reading Between the Marks",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
        "- The scaffold matters most today. Print it for anyone who struggled",
        "  reading a labelled line in Session 1.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Show how you worked it out.",
    exit_questions=("Each small space is 100 mL. The water is 3 spaces above "
                    "400. What does the jug read?",
                    "How do you work out what one small space on a jug is worth?"),
    exit_blanks=["Reading: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- One reading and one explanation. Show the counting, not just the",
        "  answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 700 mL - three spaces of 100 past 400 is 500, 600, 700.",
        "For the explanation, look for: count the SPACES in one big jump, then",
        "share the jump between them.",
        "This is the unit's key skill. Read these responses carefully and sort",
        "them into got it, nearly, and needs re-teaching before tomorrow.",
        "",
        "WATCH FOR:",
        "- Question 1 answered as 403. The spaces have been counted as ones.",
        "- Explanations that say count the lines. It is the spaces.",
    ],
    reflect_criteria=["I can work out the value of one small space on the scale.",
                      "I can read a level that sits between two labelled marks.",
                      "I can read a halfway level and write it correctly."],
    reflect_question="Turn and talk: what is the FIRST thing to work out when the "
                     "water is between two marks?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner the first thing to work out when the",
        "  water lands between two marks.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Tomorrow we write the same capacity two ways - 1 L 500 mL and 1.5 L -",
        "then compare and order. It builds straight on today's reading.",
    ],
    **YOU_DO
)
