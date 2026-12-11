"""Week 8, Session 4 - Reading Between the Marks (Year 3/4)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, numbox, step_chip,
    textbox, vocab_card,
)
import _mass_vis as V
from _mass_common import built, hinge, reteach

SESSION = 4


# ======================================================================================
# Daily Review - making both sides equal
# ======================================================================================

def _equal_sides(prs, title, prompt, icon_name, left, right, total, answer_text,
                 note_lines, step_one, step_two):
    """Balance both sides of an equation, one side totalled per click."""

    def draw(sl):
        V.balance(sl, 3.30, 2.20, w=3.40, tilt="level", left_label=left,
                  right_label=right, label_size=13, col_h=0.95, base_w=1.40)
        textbox(sl, 1.10, 4.55, 4.40, 0.70, "%s  =  %s" % (left, right), size=34,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                step_chip(sl, 6.60, 2.25, "Step 1"),
                textbox(sl, 8.10, 2.32, 4.30, 0.80, step_one, size=19, color=BLACK),
                numbox(sl, 1.13, 3.40, str(total), w=0.95, h=0.72, size=26,
                       color=ORANGE, line=ORANGE),
            )),
            capture(sl, lambda: (
                step_chip(sl, 6.60, 3.30, "Step 2"),
                textbox(sl, 8.10, 3.37, 4.30, 0.80, step_two, size=19, color=BLACK),
                numbox(sl, 4.53, 3.40, str(total), w=0.95, h=0.72, size=26,
                       color=BLUE, line=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.60, 4.45, 5.80, answer_text, size=26),
                V.rule_banner(sl, 6.60, 5.35, 5.80,
                              "Equals means SAME VALUE, not 'the answer'.",
                              size=19),
            )),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def dr_model(prs):
    return _equal_sides(
        prs, "Daily Review: make both sides equal",
        "Both sides have to make the same total.", "teacher",
        "7 + 8", "6 + 9", 15, "Both sides make 15 - it balances.",
        [
            "SAY:",
            "- Daily Review. Making both sides of an equation equal.",
            "- Watch me. Seven plus eight is fifteen. That is the left side.",
            "- Six plus nine is also fifteen. That is the right side.",
            "- Both sides make fifteen, so the balance sits level. They are equal.",
            "",
            "DO:",
            "- Point to each side of the balance as its total appears.",
            "",
            "CLICK 1 - the left side totals 15.",
            "CLICK 2 - the right side totals 15.",
            "CLICK 3 - the balance is level, and what equals really means.",
            "",
            "TEACHER NOTES:",
            "The equals sign means same value. Many students read it as 'now write",
            "the answer', which is exactly what breaks the next two questions.",
        ],
        "Add the left side: 7 + 8 = 15.",
        "Add the right side: 6 + 9 = 15.")


def dr_turn_a(prs):
    return _equal_sides(
        prs, "Your turn: 5 + 9 = 6 + ?",
        "Fill the box so both sides are equal.", "whiteboard",
        "5 + 9", "6 + ?", 14, "The missing number is 8.",
        [
            "SAY:",
            "- Your turn on your whiteboard. Five plus nine equals six plus what?",
            "- Work out one whole side first, then match it.",
            "",
            "DO:",
            "- 45 seconds, then chin it. Scan the room before you click.",
            "",
            "CLICK 1 - the left side totals 14.",
            "CLICK 2 - the right side must also make 14.",
            "CLICK 3 - the missing number.",
            "",
            "WATCH FOR:",
            "- Boards showing 14. That student has written the total in the box",
            "  instead of balancing the two sides.",
        ],
        "Add the left side: 5 + 9 = 14.",
        "The right side must also make 14. 6 + ? = 14.")


def dr_turn_b(prs):
    return _equal_sides(
        prs, "Your turn: 8 + 7 = ? + 6",
        "Fill the box so both sides are equal.", "whiteboard",
        "8 + 7", "? + 6", 15, "The missing number is 9.",
        [
            "SAY:",
            "- One more. Eight plus seven equals what plus six?",
            "- The box has moved to the front this time. Same method.",
            "",
            "DO:",
            "- 45 seconds, then chin it.",
            "",
            "CLICK 1 - the left side totals 15.",
            "CLICK 2 - the right side must also make 15.",
            "CLICK 3 - the missing number.",
            "",
            "WATCH FOR:",
            "- Students who total both sides to check their own answer. Secure.",
        ],
        "Add the left side: 8 + 7 = 15.",
        "The right side must also make 15. ? + 6 = 15.")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 437 ÷ 3",
    icon_name="teacher",
    divisor="3",
    digits=["4", "3", "7"],
    quotient=["1", "4", "5"],
    steps=[
        dict(q=(0, "1"),
             text="4 hundreds divided by 3 is 1 hundred. 1 hundred is left over."),
        dict(rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="Rename it into the tens column. 10 tens and 3 tens is 13 tens."),
        dict(q=(1, "4"),
             text="13 tens divided by 3 is 4 tens. 1 ten is left over."),
        dict(rn=(2, "1"), flag="1 ten becomes 10 ones",
             text="Rename it into the ones column. 10 ones and 7 ones is 17 ones."),
        dict(q=(2, "5"), rem=(3, "2"),
             text="17 ones divided by 3 is 5 ones, with 2 ones left over."),
    ],
    answer="437 ÷ 3 = 145 r 2",
    check="Check: 145 x 3 = 435, and 435 + 2 = 437",
    note_lines=[
        "SAY:",
        "- Watch me. 437 shared into 3 equal groups.",
        "- H, T and O over the dividend. Start on the left, in the hundreds.",
        "- Whatever is left over gets RENAMED into the next column.",
        "",
        "CLICK 1 - 4 hundreds divided by 3 is 1 hundred, 1 hundred left.",
        "CLICK 2 - rename 1 hundred as 10 tens, so tens holds 13.",
        "CLICK 3 - 13 tens divided by 3 is 4 tens, 1 ten left.",
        "CLICK 4 - rename 1 ten as 10 ones, so ones holds 17.",
        "CLICK 5 - 17 ones divided by 3 is 5 ones, remainder 2.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. Keep the pace brisk - this is automaticity work.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 684 ÷ 5",
    icon_name="whiteboard",
    divisor="5",
    digits=["6", "8", "4"],
    quotient=["1", "3", "6"],
    steps=[
        dict(q=(0, "1"),
             text="6 hundreds divided by 5 is 1 hundred. 1 hundred is left over."),
        dict(rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="10 tens and 8 tens is 18 tens."),
        dict(q=(1, "3"),
             text="18 tens divided by 5 is 3 tens. 3 tens are left over."),
        dict(rn=(2, "3"), flag="3 tens become 30 ones",
             text="30 ones and 4 ones is 34 ones."),
        dict(q=(2, "6"), rem=(3, "4"),
             text="34 ones divided by 5 is 6 ones, with 4 ones left over."),
    ],
    answer="684 ÷ 5 = 136 r 4",
    check="Check: 136 x 5 = 680, and 680 + 4 = 684",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 684 shared into 5 equal groups.",
        "- Set out the division bracket and write H, T, O on top.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click.",
        "",
        "CLICK 1 - 6 hundreds divided by 5 is 1 hundred, 1 hundred left.",
        "CLICK 2 - rename 1 hundred as 10 tens, so tens holds 18.",
        "CLICK 3 - 18 tens divided by 5 is 3 tens, 3 tens left.",
        "CLICK 4 - rename 3 tens as 30 ones, so ones holds 34.",
        "CLICK 5 - 34 ones divided by 5 is 6 ones, remainder 4.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards with no small renamed digit. Ask where the leftover went.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="3",
        digits=["4", "3", "7"],
        quotient=["1", "4", "5"],
        renames={1: "1", 2: "1"},
        remainder="2",
        answer="437 ÷ 3 = 145 r 2",
        hints=["4 hundreds divided by 3 is 1 hundred, 1 left over.",
               "Rename 1 hundred as 10 tens, so tens holds 13.",
               "Rename 1 ten as 10 ones, so ones holds 17."],
    ),
    questions=[
        ("366 ÷ 3", "122"),
        ("574 ÷ 2", "287"),
        ("812 ÷ 7", "116"),
        ("926 ÷ 4", "231 r 2"),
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
    x, y, w = 1.70, 3.70, 9.90

    def draw(sl):
        strip = V.scale_strip(sl, x, y, w, 0, 500, 100, minor=5, unit="g",
                              pointer=260, label_size=15)
        return [
            strip["base"],
            strip["minor"] + capture(sl, lambda: textbox(
                sl, x, y + 0.48, w, 0.40,
                "There are small marks between the big numbers.", size=20,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)),
            strip["pointer"] + capture(sl, lambda: textbox(
                sl, x, y + 1.00, w, 0.40,
                "The arrow is NOT on a labelled number. It is between 200 and 300.",
                size=20, bold=True, color=RED, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: V.rule_banner(
                sl, 2.60, 5.75, 8.10,
                "Real readings usually land between the marks.", size=21)),
        ]

    return built(prs, "The arrow is between the marks!", "whiteboard", draw, [
        "SAY:",
        "- Look at this scale. The arrow is NOT on a labelled mark.",
        "- It has landed somewhere between 200 and 300.",
        "- What could the mass be? Write your best read on your whiteboard.",
        "",
        "DO:",
        "- Take guesses, but do NOT confirm an answer yet. We work it out in the",
        "  I Do.",
        "",
        "CLICK 1 - the scale.",
        "CLICK 2 - the small marks in between.",
        "CLICK 3 - the arrow, landing between two labels.",
        "CLICK 4 - why this matters.",
        "",
        "WATCH FOR:",
        "- Students who notice the small marks and start counting them. That is",
        "  exactly the move today's lesson teaches.",
    ], prompt="Write your best read on your whiteboard.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_unmarked(sl, cx, cy, cw, ch):
    V.scale_strip(sl, cx - 2.05, cy + 1.30, 4.10, 0, 200, 100, minor=5, unit=None,
                  label_size=15)
    V.ring(sl, cx - 0.50, cy + 1.20, 1.00, 0.42)
    textbox(sl, cx - 2.00, cy + 2.00, 4.00, 0.34, "the small marks in between",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_halfway(sl, cx, cy, cw, ch):
    V.scale_strip(sl, cx - 2.05, cy + 1.30, 4.10, 1, 3, 1, minor=2, unit=None,
                  label_size=15, pointer=1.5)
    textbox(sl, cx - 2.00, cy + 2.00, 4.00, 0.34, "halfway between 1 and 2 = 1.5",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two ideas today.",
    "- The unmarked marks are the small marks between the big numbers.",
    "- Halfway between two numbers is the point five amount.",
    "- Halfway between 1 and 2 is one and a half, and we write it 1.5.",
    "",
    "DO:",
    "- Point to a small mark, then to a halfway point, as you say each phrase.",
    "- Choral response on each phrase, twice.",
]


def vocab_unmarked(prs):
    def example(sl, x, y):
        V.scale_strip(sl, x + 0.50, y + 0.66, 4.30, 0, 200, 100, minor=5, unit="g",
                      label_size=14)
        V.gap_brace(sl, x + 0.50, y + 1.02, 4.30, 0, 200, 100, 120, "1 gap",
                    depth=0.24)
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.34,
                "5 small gaps between 100 and 200.", size=16, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.scale_strip(sl, x + 0.50, y + 0.66, 4.30, 0, 200, 100, unit="g",
                      label_size=14)
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.68,
                "No small marks at all. This scale can only be read on the big "
                "numbers.", size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Unmarked marks",
        "The small marks between the labelled numbers. They have no number on them.",
        ["Count the GAPS between two", "labelled numbers, then share."],
        ["With no small marks there is", "nothing in between to count."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Unmarked marks. Say it with me.",
            "- They are the small marks between the big labelled numbers.",
            "- Nobody wrote a number on them, so we have to work out what they",
            "  are worth.",
            "- Count the GAPS, not the marks. Five gaps between 100 and 200.",
            "",
            "DO:",
            "- Point along the gaps and count them out loud: 1, 2, 3, 4, 5.",
            "",
            "WATCH FOR:",
            "- Students who count the lines instead of the spaces between them.",
        ])


def vocab_halfway(prs):
    def example(sl, x, y):
        V.scale_strip(sl, x + 0.50, y + 0.80, 4.30, 1, 3, 1, minor=2, unit="kg",
                      label_size=16, pointer=1.5)
        textbox(sl, x + 0.20, y + 1.42, 4.90, 0.34,
                "Halfway between 1 and 2 is 1.5 kg.", size=16, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.82, 4.90, 0.34,
                "One and a half kilograms.", size=15, color=CHALK,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.scale_strip(sl, x + 0.50, y + 0.80, 4.30, 1, 3, 1, minor=2, unit="kg",
                      label_size=16, pointer=1.5)
        textbox(sl, x + 0.20, y + 1.42, 4.90, 0.34, "1.2 kg", size=22, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.86, 4.90, 0.34,
                "Point 2 is not a half. Halfway is .5", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Halfway",
        "The point exactly between two numbers. We write it as .5",
        ["Halfway between 2 and 3", "is 2.5 - two and a half."],
        ["'Between 1 and 2' does not", "mean 1.2. Halfway is 1.5."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Halfway. Say it with me.",
            "- Halfway between two whole numbers is the point five amount.",
            "- Halfway between one and two is one and a half. We write 1.5.",
            "- Careful: 1.2 is not a half. It only looks like 'between 1 and 2'.",
            "",
            "DO:",
            "- Fold a piece of paper in half as you say the word halfway.",
            "",
            "WATCH FOR:",
            "- Students writing 1.2 for halfway. That is today's second hinge.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    x, y, w = 5.30, 3.40, 7.10

    def draw(sl):
        V.scale_strip(sl, x, y, w, 0, 300, 100, minor=5, unit="g", pointer=260,
                      label_size=15)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 2.60, 0.80,
                        "Count the GAPS, not the marks.", size=19, color=BLACK),
            )) + [s for i in range(5)
                  for s in V.gap_brace(sl, x, y + 0.46, w, 0, 300,
                                       100 + i * 20, 120 + i * 20, str(i + 1),
                                       depth=0.20, size=12)],
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.20, "Step 2"),
                textbox(sl, 2.45, 3.27, 2.60, 0.80,
                        "Share the 100 between the 5 gaps.", size=19, color=BLACK),
                V.share_sentence(sl, x, y + 1.20, w, "100 g  shared by 5 gaps  =  "
                                                     "20 g each"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.20, "Step 3"),
                textbox(sl, 2.45, 4.27, 2.60, 0.80,
                        "Count on from 200 in 20s.", size=19, color=BLACK),
            )) + [s for hop in V.hops(sl, x, y, w, 0, 300, 20, from_value=200,
                                      to_value=260,
                                      label_fmt=lambda v: "%d" % v) for s in hop],
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.20, 4.20, "260 g", size=30),
                V.rule_banner(sl, 5.30, 5.35, 7.10,
                              "Count the gaps. Share. Then count on.", size=20),
            )),
        ]

    return built(prs, "Watch me: what is one small mark worth?", "teacher", draw, [
        "SAY:",
        "- Watch me. The arrow is between 200 and 300, so I cannot just read it.",
        "- First I count the GAPS between two big numbers. One, two, three, four,",
        "  five. Five gaps.",
        "- The whole 100 grams is shared between those five gaps.",
        "- 100 shared by 5 is 20. So one small mark is worth 20 grams.",
        "- Now I count on from 200 in twenties: 220, 240, 260.",
        "- The mass is 260 grams.",
        "",
        "DO:",
        "- Point and count the five gaps out loud with the class.",
        "- Write 100 divided by 5 equals 20 on the board as you say it.",
        "",
        "CLICK 1 - the five gaps.",
        "CLICK 2 - sharing the 100 between them.",
        "CLICK 3 - counting on in 20s.",
        "CLICK 4 - the reading and the routine.",
        "",
        "MISCONCEPTION:",
        "Students count each small mark as 1 and read this as 203. Gaps first,",
        "then share, then count on. Model it slowly, twice.",
    ], prompt="The arrow is between two labels. What do I work out first?")


def i_do_2(prs):
    x, y, w = 5.20, 3.90, 7.00

    def draw(sl):
        V.scale_strip(sl, x, y, w, 0, 3, 1, minor=2, unit="kg", pointer=2.5,
                      label_size=20)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.25, "Step 1"),
                textbox(sl, 2.45, 2.32, 2.55, 0.80,
                        "This scale is in kilograms.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.30, "Step 2"),
                textbox(sl, 2.45, 3.37, 2.55, 0.80,
                        "One small mark sits halfway.", size=19, color=BLACK),
                V.gap_brace(sl, x, y + 0.52, w, 0, 3, 2, 2.5, "half", depth=0.24),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.35, "Step 3"),
                textbox(sl, 2.45, 4.42, 2.55, 0.80,
                        "So it is two and a half.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 5.20, 5.35, 7.00, "2.5 kg", size=32),
                V.rule_banner(sl, 0.95, 5.45, 3.30, "Halfway = .5", size=20),
            )),
        ]

    return built(prs, "Watch me: whole and part - 2.5 kg", "teacher", draw, [
        "SAY:",
        "- Now a kilogram scale. The big marks are 1 kilogram apart.",
        "- There is one small mark exactly halfway between each pair.",
        "- The arrow is on the halfway mark between 2 and 3.",
        "- Halfway between two and three is two and a half.",
        "- We write that 2 point 5 kilograms.",
        "",
        "DO:",
        "- Point to the halfway mark, then say two and a half, then say 2.5.",
        "- Say both forms every time so students connect them.",
        "",
        "CLICK 1 - the unit is kilograms.",
        "CLICK 2 - the halfway mark.",
        "CLICK 3 - reading it as two and a half.",
        "CLICK 4 - the written form, and the rule.",
        "",
        "TEACHER NOTES:",
        "Connect 'two and a half' to '2.5' out loud every time. The words come",
        "first, the notation second.",
    ], prompt="Only one small mark between each pair. Where does it sit?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    x, y, w = 1.30, 3.35, 10.70

    def draw(sl):
        V.scale_strip(sl, x, y, w, 0, 300, 100, minor=5, unit="g", pointer=180,
                      label_size=15)
        return [
            capture(sl, lambda: V.share_sentence(
                sl, x, y + 0.48, w, "100 g shared by 5 gaps  =  20 g per mark")),
            [s for hop in V.hops(sl, x, y, w, 0, 300, 20, from_value=100,
                                 to_value=180, label_fmt=lambda v: "%d" % v)
             for s in hop],
            capture(sl, lambda: (
                V.answer_banner(sl, 3.60, 4.35, 5.20, "180 g", size=30),
                icon(sl, "tick", 9.00, 4.32, 0.72),
            )),
        ]

    return hinge(
        prs,
        "Read the scale. What does it say?",
        "Each small mark is 20 g. The arrow is between 100 and 200.",
        draw,
        "Counting each small mark as 1",
        "Students see four small marks past 100 and read 104, or count the marks "
        "as ordinary numbers and land on 140. Small marks are not worth 1 - on "
        "this scale each one is worth 20 g. Go back to the gaps: five gaps share "
        "100 g, so each gap is 20 g, and four of them past 100 is 180 g.",
        [
            "SAY:",
            "- Whiteboards up. The small marks are 20 grams each.",
            "- The arrow is between 100 and 200. Count on and write the mass.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - what one small mark is worth.",
            "CLICK 2 - counting on in 20s to the arrow.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 180 g. Move to the We Do.",
            "PIVOT if boards show 104 or 140 - the mark value has been skipped.",
            "Use the optional re-teach slide that follows, then re-check.",
        ])


def reteach_1(prs):
    def draw(sl):
        x, y, w = 1.80, 3.30, 9.70
        V.scale_strip(sl, x, y, w, 0, 100, 100, minor=5, unit="g", label_size=17)
        for i in range(5):
            V.gap_brace(sl, x, y + 0.46, w, 0, 100, i * 20, (i + 1) * 20,
                        str(i + 1), depth=0.24, size=15)
        V.share_sentence(sl, x, y + 1.30, w, "100  shared by  5 gaps  =  20 each",
                         size=26)
        V.rule_banner(sl, 2.40, 5.10, 8.50,
                      "Count the GAPS. Then share the 100 between them.", size=20)
        textbox(sl, 0.95, 5.90, 11.40, 0.45,
                "Re-check together: a new scale has 4 gaps between 0 and 100. What "
                "is one mark worth?", size=20, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)

    return reteach(prs, "Share the 100 between the gaps",
                   "First job: what is ONE small mark worth?",
                   draw, [
                       "SAY:",
                       "- Another way in. Forget the arrow for a moment.",
                       "- First job: what is ONE small mark worth?",
                       "- Count the gaps between two big numbers. One, two, three,",
                       "  four, five.",
                       "- Now share the 100 between them. 100 divided by 5 is 20.",
                       "- Every small mark is worth 20 grams.",
                       "",
                       "DO:",
                       "- Write 100 divided by 5 equals 20 on the board.",
                       "- Re-check with 4 gaps: 100 divided by 4 is 25.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.scale_strip(sl, 0.95, 3.05, 4.60, 0, 500, 100, minor=2, unit="g",
                      pointer=350, label_size=13)
        textbox(sl, 0.95, 3.66, 4.60, 0.34, "Done for you: small marks are 50 g",
                size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 4.02, 4.60, 0.34, "This one reads 350 g", size=16,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        V.dial(sl, 8.60, 3.85, 1.70, 0, 500, 100, value=450, unit="g", minor=2)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.70, "Step 1"),
                textbox(sl, 2.45, 4.77, 3.10, 0.80,
                        "How many gaps between two big numbers?", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 5.75, "Step 2"),
                textbox(sl, 2.45, 5.82, 3.10, 0.80,
                        "Two gaps, so one small mark is 50 g.", size=19,
                        color=BLACK),
                textbox(sl, 10.60, 3.05, 2.20, 0.60, "one mark = 50 g", size=17,
                        bold=True, color=ORANGE),
            )),
            capture(sl, lambda: V.answer_banner(sl, 6.90, 5.95, 5.50,
                                                "The dial reads 450 g", size=26)),
        ]

    return built(prs, "Together: read between the marks", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. On the left, we already worked out one small mark",
        "  is 50 grams, and the pointer reads 350.",
        "- On the right, read the dial. Same order.",
        "- How many gaps between two big numbers? What is one mark worth?",
        "- Then where is the needle?",
        "",
        "DO:",
        "- 90 seconds with a partner, then cold call two pairs.",
        "- Ask for the mark value first, then the reading.",
        "",
        "CLICK 1 - count the gaps on the dial.",
        "CLICK 2 - two gaps, so 50 g per mark.",
        "CLICK 3 - the reading.",
        "",
        "WATCH FOR:",
        "- Pairs who find the mark value before reading. That is the habit we want.",
    ], prompt="With your partner: what is one small mark worth on the dial?",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    x, y, w = 2.20, 4.15, 8.90

    def draw(sl):
        V.option_card(sl, 1.60, 2.10, 4.20, 0.85, "A")
        textbox(sl, 2.30, 2.20, 3.30, 0.65, "1.5 kg", size=26, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        V.option_card(sl, 7.10, 2.10, 4.20, 0.85, "B")
        textbox(sl, 7.80, 2.20, 3.30, 0.65, "1.2 kg", size=26, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        V.scale_strip(sl, x, y, w, 0, 3, 1, minor=2, unit="kg", pointer=1.5,
                      label_size=20)
        return [
            capture(sl, lambda: V.gap_brace(
                sl, x, y + 0.52, w, 0, 3, 1, 1.5, "half a kilogram", depth=0.26)),
            capture(sl, lambda: textbox(
                sl, 1.60, 3.05, 4.70, 0.80,
                ["Half of 1 kg is 500 g.", "And 500 g is .5 of a kilogram."],
                size=18, bold=True, color=GREEN, space_after=3)),
            capture(sl, lambda: (
                V.answer_banner(sl, 1.60, 2.10, 4.20, "1.5 kg", size=26, h=0.85),
                icon(sl, "tick", 5.95, 2.08, 0.80),
            )),
        ]

    return hinge(
        prs,
        "Halfway between 1 kg and 2 kg is...?",
        "Thumbs UP for 1.5 kg, thumbs DOWN for 1.2 kg.",
        draw,
        "Reading 'between 1 and 2' as 1.2",
        "The words 'between 1 and 2' sound like they should produce 1 point 2, and "
        "the digits 1 and 2 are both sitting right there on the scale. But the "
        "decimal part says how far past the whole number we have gone, not which "
        "two numbers we are between. Half of a kilogram is 500 g, which is .5 - so "
        "halfway is 1.5 kg every time.",
        [
            "SAY:",
            "- Hinge question. The pointer is exactly halfway between 1 kg and 2 kg.",
            "- Is that 1.5 kilograms or 1.2 kilograms?",
            "- Thumbs up for 1.5, thumbs down for 1.2.",
            "",
            "DO:",
            "- 15 seconds thinking time, then thumbs. Scan before you click.",
            "",
            "CLICK 1 - the halfway gap marked on the scale.",
            "CLICK 2 - half of a kilogram is 500 g, which is .5",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more thumb UP for 1.5 kg.",
            "PIVOT if thumbs go down - use the optional re-teach slide that",
            "follows, then re-check: halfway between 3 kg and 4 kg is what?",
        ],
        icon_name="thumb")


def reteach_2(prs):
    def draw(sl):
        V.scale_strip(sl, 1.80, 3.10, 4.40, 0, 1, 1, minor=2, unit="kg",
                      label_size=18, pointer=0.5)
        textbox(sl, 1.80, 3.58, 4.40, 0.34, "Cut one kilogram in half.", size=17,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.benchmark_tile(sl, 7.20, 2.70, 2.60, 1.35, "Half a kilogram", "500 g",
                         None)
        textbox(sl, 10.20, 2.95, 2.60, 0.80, "and 500 g is .5 of a kilogram",
                size=17, bold=True, color=GREEN)
        V.scale_strip(sl, 1.80, 4.95, 8.90, 1, 3, 1, minor=2, unit="kg",
                      label_size=18, pointer=1.5)
        textbox(sl, 1.80, 5.55, 8.90, 0.34,
                "So halfway between 1 and 2 is 1 and a half: 1.5 kg.", size=19,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        V.rule_banner(sl, 2.40, 6.00, 8.50,
                      "The .5 means a half. It is not the number 2.", size=20)
        textbox(sl, 0.95, 6.75, 11.40, 0.40,
                "Re-check together: halfway between 3 kg and 4 kg is ___ kg?",
                size=20, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Half of a kilogram",
                   "Start with one kilogram and cut it in half.",
                   draw, [
                       "SAY:",
                       "- Picture cutting one kilogram in half.",
                       "- Half a kilogram is 500 grams. Half is point five.",
                       "- So halfway between 1 kg and 2 kg is one kilogram and a",
                       "  half. One and a half. 1.5 kg.",
                       "- The point five means a half. It has nothing to do with",
                       "  the 2.",
                       "",
                       "DO:",
                       "- Fold a sheet of paper in half as you say half.",
                       "- Re-check with 3 and 4 before you move on.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "What does this scale read?", size=19,
            bold=True, color=BLACK)
    V.scale_strip(sl, x + 0.45, y + 1.00, 4.05, 0, 300, 100, minor=5, unit="g",
                  pointer=260, label_size=12)
    V.share_sentence(sl, x + 0.25, y + 1.48, 4.45, "100 g  by 5 gaps  =  20 g",
                     size=16)
    textbox(sl, x + 0.25, y + 1.96, 4.45, 0.34,
            "1. Count the gaps: 5.", size=15, color=RED, align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 2.34, 4.45, 0.34,
            "2. Share: one mark = 20 g.", size=15, color=RED,
            align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 2.72, 4.45, 0.34,
            "3. Count on: 220, 240, 260.", size=15, color=RED,
            align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.60, y + 3.16, 3.75, "260 g", size=24, h=0.58)


YOU_DO = dict(
    you_do_title="Your turn: reading between the marks",
    you_do_steps=["First: count the gaps.",
                  "Next: share to find one mark.",
                  "Then: count on to the arrow."],
    you_do_columns=[
        ("mild", "Mild", ["Gaps counted for you", "Read 4 pointers"],
         "Enabling Scaffold - the counting on is started."),
        ("warm", "Warm", ["One mark = ? x3", "Read 5 pointers", "2 in kg"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Marks of 25 g", "Whole-and-part kg", "Explain how"],
         "Extension - finer scales and reasoning."),
    ],
    you_do_callout="Count the GAPS. Share. Then count on.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Work out what one small mark is worth BEFORE you read any pointer.",
        "- Write it down. Do not do it in your head.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you and",
        "  count the gaps aloud together on the first scale.",
        "- Circulate and check the mark value is written before the reading.",
        "",
        "WATCH FOR:",
        "- Readings that jump straight to a number. Ask: what is one mark worth?",
    ],
)


SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Mass: Reading Between the Marks",
    header_notes=[
        "SAY:",
        "- Yesterday the pointer sat right on a mark. Today it lands in between.",
        "- We learn to work out what the small marks are worth.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 4 of 5. This is the hardest skill in the unit and was the",
        "largest gap at mid-year, so go slowly and model the counting twice.",
        "The key move is counting GAPS rather than marks, then dividing. Everything",
        "else follows from that.",
    ],
    review_focus="Making Both Sides Equal",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Making both sides of an equation equal.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Equivalence means same value, not 'write the answer here'. Watch for",
        "students who put the total in the box.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Between the Marks",
    launch_materials="An analogue scale with fine marks, for a quick demo",
    launch_notes=[
        "SAY:",
        "- For the Launch you just need your whiteboard.",
        "",
        "DO:",
        "- If you have an analogue scale, weigh something in front of the class.",
        "  Real readings almost never land on a labelled number.",
        "- Print the practice sheet and the scaffold before the lesson.",
    ],
    launch=launch,
    intention="We are learning to read mass when the pointer is between the marks.",
    criteria=["I can count the small marks between two labelled numbers.",
              "I can work out what one small mark is worth.",
              "I can read whole-and-part amounts like 2.5 kg."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is just counting.",
        "The second is today's threshold and the one the first hinge checks.",
        "The third is the whole-and-part reading the second hinge checks.",
    ],
    word_a="Unmarked marks",
    word_b="Halfway",
    mini_a=mini_unmarked,
    mini_b=mini_halfway,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_unmarked,
    vocab_b=vocab_halfway,
    explore_title="Reading Between the Marks",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
        "- The scaffold matters most today. Print it for anyone who struggled in",
        "  Session 3.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Show how you worked it out.",
    exit_questions=("Small marks are 20 g each. The arrow is 4 marks past 300. "
                    "What does the scale read?",
                    "The needle is halfway between 3 kg and 4 kg. Write the mass "
                    "in kilograms."),
    exit_blanks=["Reading: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two readings. Show the counting, not just the answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 380 g - four marks of 20 g past 300 is 320, 340, 360, 380.",
        "3.5 kg - halfway is a half, which is written .5",
        "This is the unit's key skill. Read these responses carefully and sort them",
        "into got it, nearly, and needs re-teaching before tomorrow.",
        "",
        "WATCH FOR:",
        "- Question 1 answered as 304. The mark value has been ignored.",
        "- Question 2 answered as 3.4. Halfway has been read as 'between 3 and 4'.",
    ],
    reflect_criteria=["I can count the small marks between two labelled numbers.",
                      "I can work out what one small mark is worth.",
                      "I can read whole-and-part amounts like 2.5 kg."],
    reflect_question="Turn and talk: what is the FIRST thing to work out when the "
                     "pointer is between two marks?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner the first thing to work out when the",
        "  pointer lands between two marks.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Tomorrow we pull the whole unit together: estimate, compare and order",
        "mass, and choose the best unit.",
    ],
    **YOU_DO
)
