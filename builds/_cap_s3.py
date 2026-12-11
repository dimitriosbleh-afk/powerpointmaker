"""Week 9, Session 3 - Litres and Millilitres Together (Year 3/4).

Folds source lessons 4 and 5: write the same capacity as mixed units and as a
decimal, then choose a jug, compare and order.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, partition_row,
    step_chip, textbox, vocab_card,
)
import _cap_vis as V
from _cap_common import built, hinge, reteach

SESSION = 3


# ======================================================================================
# Daily Review - subtraction by splitting the place value
# ======================================================================================

def _split_review(prs, title, prompt, icon_name, total, taken, keep, chunk,
                  answer, note_lines):
    """total - taken, done by splitting `total` into keep + chunk."""
    part = chunk - taken

    def draw(sl):
        textbox(sl, 1.10, 2.30, 5.20, 0.80, "%d  -  %d" % (total, taken),
                size=44, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                step_chip(sl, 1.10, 3.45, "Step 1"),
                textbox(sl, 2.60, 3.52, 3.60, 0.80,
                        "Split %d into %d and %d." % (total, keep, chunk),
                        size=19, color=BLACK),
                partition_row(sl, 7.10, 3.35, [str(keep), str(chunk)], size=26,
                              box_w=1.35, box_h=0.78),
            )),
            capture(sl, lambda: (
                step_chip(sl, 1.10, 4.45, "Step 2"),
                textbox(sl, 2.60, 4.52, 3.60, 0.80,
                        "%d - %d = %d." % (chunk, taken, part), size=19,
                        color=BLACK),
                textbox(sl, 7.10, 4.45, 5.10, 0.50,
                        "%d  -  %d  =  %d" % (chunk, taken, part), size=26,
                        bold=True, color=ORANGE),
            )),
            capture(sl, lambda: (
                step_chip(sl, 1.10, 5.45, "Step 3"),
                textbox(sl, 2.60, 5.52, 3.60, 0.80,
                        "Put it back together: %d + %d." % (keep, part),
                        size=19, color=BLACK),
                textbox(sl, 7.10, 5.45, 5.10, 0.50,
                        "%d  +  %d  =  %d" % (keep, part, answer), size=26,
                        bold=True, color=BLUE),
            )),
            capture(sl, lambda: V.answer_banner(
                sl, 7.10, 6.20, 5.10, "%d - %d = %d" % (total, taken, answer),
                size=28)),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def dr_model(prs):
    return _split_review(
        prs, "Daily Review: split to subtract",
        "Split the big number so the subtraction becomes easy.", "teacher",
        3000, 260, 2700, 300, 2740,
        [
            "SAY:",
            "- Daily Review. Subtracting from a round number.",
            "- Three thousand take two hundred and sixty looks hard, so I split",
            "  the three thousand into two thousand seven hundred and three",
            "  hundred.",
            "- Now the subtraction is easy: three hundred take two hundred and",
            "  sixty is forty.",
            "- Put it back together: two thousand seven hundred and forty.",
            "",
            "DO:",
            "- Write the split on the board as you say it.",
            "",
            "CLICK 1 - split the big number.",
            "CLICK 2 - do the easy subtraction.",
            "CLICK 3 - recombine.",
            "CLICK 4 - the answer.",
            "",
            "TEACHER NOTES:",
            "Splitting off a chunk that is just bigger than what you are taking",
            "away keeps every step mental. No algorithm needed.",
        ])


def dr_turn_a(prs):
    return _split_review(
        prs, "Your turn: 5000 - 240",
        "Split the 5000, then subtract. Show your thinking.", "whiteboard",
        5000, 240, 4700, 300, 4760,
        [
            "SAY:",
            "- Your turn on your whiteboard. Five thousand take two hundred and",
            "  forty.",
            "- Split the five thousand the same way I did.",
            "",
            "DO:",
            "- 60 seconds, then chin it. Scan the room before you click.",
            "",
            "CLICK 1 - split the big number.",
            "CLICK 2 - the easy subtraction.",
            "CLICK 3 - recombine.",
            "CLICK 4 - the answer.",
            "",
            "WATCH FOR:",
            "- Students who split off only 200. Then 200 - 240 will not work -",
            "  the chunk has to be bigger than what you are taking away.",
        ])


def dr_turn_b(prs):
    return _split_review(
        prs, "Your turn: 4000 - 180",
        "Split the 4000, then subtract. Show your thinking.", "whiteboard",
        4000, 180, 3800, 200, 3820,
        [
            "SAY:",
            "- One more. Four thousand take one hundred and eighty.",
            "- This time you only need to split off two hundred.",
            "",
            "DO:",
            "- 60 seconds, then chin it.",
            "",
            "CLICK 1 - split the big number.",
            "CLICK 2 - the easy subtraction.",
            "CLICK 3 - recombine.",
            "CLICK 4 - the answer.",
            "",
            "WATCH FOR:",
            "- Students who choose the smallest chunk that still works. That is",
            "  the efficient move - name it out loud when you see it.",
        ])


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 812 ÷ 5",
    icon_name="teacher",
    divisor="5",
    digits=["8", "1", "2"],
    quotient=["1", "6", "2"],
    steps=[
        dict(q=(0, "1"),
             text="8 hundreds divided by 5 is 1 hundred. 3 hundreds are left over."),
        dict(rn=(1, "3"), flag="3 hundreds become 30 tens",
             text="Rename them into the tens column. 30 tens and 1 ten is 31 tens."),
        dict(q=(1, "6"),
             text="31 tens divided by 5 is 6 tens. 1 ten is left over."),
        dict(rn=(2, "1"), flag="1 ten becomes 10 ones",
             text="Rename it into the ones column. 10 ones and 2 ones is 12 ones."),
        dict(q=(2, "2"), rem=(3, "2"),
             text="12 ones divided by 5 is 2 ones, with 2 ones left over."),
    ],
    answer="812 ÷ 5 = 162 r 2",
    check="Check: 162 x 5 = 810, and 810 + 2 = 812",
    note_lines=[
        "SAY:",
        "- Our last short division of the week. 812 shared into 5 equal groups.",
        "- H, T and O over the dividend. Start on the left.",
        "- Whatever is left over gets RENAMED into the next column.",
        "",
        "CLICK 1 - 8 hundreds divided by 5 is 1 hundred, 3 hundreds left.",
        "CLICK 2 - rename 3 hundreds as 30 tens, so tens holds 31.",
        "CLICK 3 - 31 tens divided by 5 is 6 tens, 1 ten left.",
        "CLICK 4 - rename 1 ten as 10 ones, so ones holds 12.",
        "CLICK 5 - 12 ones divided by 5 is 2 ones, remainder 2.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. Third session running - most students should",
        "be setting this out without prompting now.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 705 ÷ 3",
    icon_name="whiteboard",
    divisor="3",
    digits=["7", "0", "5"],
    quotient=["2", "3", "5"],
    steps=[
        dict(q=(0, "2"),
             text="7 hundreds divided by 3 is 2 hundreds. 1 hundred is left over."),
        dict(rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="There were no tens to start with, so the tens column now "
                  "holds 10."),
        dict(q=(1, "3"),
             text="10 tens divided by 3 is 3 tens. 1 ten is left over."),
        dict(rn=(2, "1"), flag="1 ten becomes 10 ones",
             text="10 ones and 5 ones is 15 ones."),
        dict(q=(2, "5"), text="15 ones divided by 3 is 5 ones. Nothing left over."),
    ],
    answer="705 ÷ 3 = 235",
    check="Check: 235 x 3 = 705",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 705 shared into 3 equal groups.",
        "- Look at the tens column before you start. There is a zero sitting",
        "  there.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click.",
        "",
        "CLICK 1 - 7 hundreds divided by 3 is 2 hundreds, 1 hundred left.",
        "CLICK 2 - rename 1 hundred as 10 tens. The empty column now holds 10.",
        "CLICK 3 - 10 tens divided by 3 is 3 tens, 1 ten left.",
        "CLICK 4 - rename 1 ten as 10 ones, so ones holds 15.",
        "CLICK 5 - 15 ones divided by 3 is 5 ones, nothing left.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "A zero in the dividend does not mean skip the column. The column starts",
        "empty and the rename fills it.",
        "",
        "WATCH FOR:",
        "- Boards showing 25. The tens column was skipped rather than renamed",
        "  into.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="5",
        digits=["8", "1", "2"],
        quotient=["1", "6", "2"],
        renames={1: "3", 2: "1"},
        remainder="2",
        answer="812 ÷ 5 = 162 r 2",
        hints=["8 hundreds divided by 5 is 1 hundred, 3 left over.",
               "Rename 3 hundreds as 30 tens, so tens holds 31.",
               "Rename 1 ten as 10 ones, so ones holds 12."],
    ),
    questions=[
        ("686 ÷ 2", "343"),
        ("792 ÷ 6", "132"),
        ("954 ÷ 6", "159"),
        ("869 ÷ 7", "124 r 1"),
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
    x, y, w, h = 2.60, 2.20, 1.60, 4.05

    def draw(sl):
        V.jug(sl, x, y, w, h, 3, 1, minor=2, level=1.5, unit="litres",
              label_size=16, pointer=True)
        return [
            capture(sl, lambda: textbox(
                sl, 6.60, 2.55, 6.00, 0.50,
                "The water is between 1 L and 2 L.", size=24, bold=True,
                color=CHALK)),
            capture(sl, lambda: textbox(
                sl, 6.60, 3.35, 6.00, 0.50,
                "Sam says: 1 litre 500 millilitres.", size=24, bold=True,
                color=BLUE)),
            capture(sl, lambda: textbox(
                sl, 6.60, 4.15, 6.00, 0.50,
                "Ari says: 1 and a half litres.", size=24, bold=True,
                color=ORANGE)),
            capture(sl, lambda: V.rule_banner(
                sl, 6.60, 5.15, 6.00, "They are BOTH right.", size=24, h=0.62)),
        ]

    return built(prs, "Two ways to say the same amount", "choral", draw, [
        "SAY:",
        "- Look at the jug. The water is between 1 litre and 2 litres.",
        "- Sam reads it as one litre and five hundred millilitres.",
        "- Ari reads it as one and a half litres.",
        "- Who is right? They both are. It is the same amount of water, said two",
        "  different ways.",
        "- Today we learn to write it both ways, and to swap between them.",
        "",
        "DO:",
        "- Choral response: how much water is in the jug? Take both answers.",
        "",
        "CLICK 1 - the water is between two whole litres.",
        "CLICK 2 - the mixed-unit reading.",
        "CLICK 3 - the decimal reading.",
        "CLICK 4 - both are right.",
        "",
        "WATCH FOR:",
        "- Students who insist one of them must be wrong. That is the idea this",
        "  lesson unpicks.",
    ], prompt="Two students read the same jug. Who is right?")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_mixed(sl, cx, cy, cw, ch):
    V.jug(sl, cx - 1.55, cy + 0.20, 1.05, 2.05, 2, 1, minor=2, level=1.5,
          unit=None, label_size=13, handle=False, pointer=True)
    textbox(sl, cx + 0.14, V.jug_y(cy + 0.20, 2.05, 0, 2, 1.5) - 0.18, 1.90,
            0.36, "1 L 500 mL", size=17, bold=True, color=BLUE,
            anchor=MSO_ANCHOR.MIDDLE)
    textbox(sl, cx - 2.00, cy + 2.32, 4.00, 0.34, "whole litres, then the "
            "millilitres", size=15, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)


def mini_decimal(sl, cx, cy, cw, ch):
    V.tenths_bar(sl, cx - 1.85, cy + 0.55, 3.70, 0.55, 5)
    textbox(sl, cx - 1.85, cy + 1.24, 3.70, 0.34, "5 strips of 100 mL = 500 mL",
            size=14, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 1.85, cy + 1.64, 3.70, 0.44, "1.5 L", size=26, bold=True,
            color=ORANGE, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.00, cy + 2.24, 4.00, 0.34, "the half written after the "
            "point", size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two ways of writing the same amount.",
    "- Mixed units: whole litres, then the millilitres left over. 1 L 500 mL.",
    "- A decimal: the litres, then the part of a litre after the point. 1.5 L.",
    "- Say them with me. Same water, two ways of writing it.",
    "",
    "DO:",
    "- Point to the jug, then to the shaded strips, so they see the same amount",
    "  twice.",
    "- Choral response on each phrase, twice.",
]


def vocab_mixed(prs):
    def example(sl, x, y):
        V.jug(sl, x + 0.55, y + 0.06, 1.00, 1.95, 2, 1, minor=2, level=1.5,
              unit=None, label_size=12, handle=False)
        V.equals_row(sl, x + 2.00, y + 0.70, 3.10, "1 L", "500 mL", size=20,
                     gap=0.50)
        textbox(sl, x + 0.20, y + 2.06, 4.90, 0.34,
                "One whole litre, and 500 mL more.", size=16, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.jug(sl, x + 0.55, y + 0.06, 1.00, 1.95, 2, 1, minor=2, level=1.5,
              unit=None, label_size=12, handle=False)
        textbox(sl, x + 2.00, y + 0.70, 3.10, 0.50, "1 L 5 mL", size=22,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 2.06, 4.90, 0.34,
                "5 mL is a teaspoon, not half a litre.", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Mixed units",
        "Whole litres first, then the millilitres left over.",
        ["1 L 500 mL means one whole", "litre and 500 mL more."],
        ["1 L 5 mL is one litre and", "a teaspoon - nowhere near."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Mixed units. Say it with me.",
            "- We write the whole litres first, then the millilitres left over.",
            "- This jug is one whole litre, and then five hundred millilitres",
            "  more. We write 1 L 500 mL.",
            "- Careful: 1 L 5 mL would be one litre and a teaspoon. Nowhere near",
            "  the same.",
            "",
            "DO:",
            "- Pour a 1 L carton into a 2 L jug, then add half a carton more.",
            "",
            "WATCH FOR:",
            "- Students dropping zeros. 500 mL is not 50 or 5.",
        ])


def vocab_decimal(prs):
    def example(sl, x, y):
        V.tenths_bar(sl, x + 0.30, y + 0.30, 4.60, 0.58, 5,
                     label="one litre, cut into ten strips of 100 mL")
        textbox(sl, x + 0.20, y + 1.32, 4.90, 0.44, "half shaded  =  0.5 L",
                size=20, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.88, 4.90, 0.34,
                "so 1 L 500 mL is written 1.5 L", size=16, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.tenths_bar(sl, x + 0.30, y + 0.30, 4.60, 0.58, 5)
        textbox(sl, x + 0.20, y + 1.02, 4.90, 0.44, "0.5 L  =  5 mL ?", size=20,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.60, 4.90, 0.68,
                "No. Five of the ten strips is 500 mL, not 5 mL. The point does "
                "not shrink it to a teaspoon.", size=16, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Decimal",
        "The litres, then the part of a litre written after the point.",
        ["0.5 L is half a litre,", "which is 500 mL."],
        ["0.5 L is not 5 mL.", "Half a litre is 500 mL."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Decimal. Say it with me.",
            "- Picture one litre cut into ten equal strips. Each strip is one",
            "  hundred millilitres.",
            "- Half the litre is five strips. Five out of ten. We write that 0.5.",
            "- So one litre and five hundred millilitres is written 1.5 litres.",
            "",
            "DO:",
            "- Count the ten strips aloud, then shade five with your finger.",
            "",
            "WATCH FOR:",
            "- Students who read 0.5 L as 5 mL. That is today's first hinge.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    x, y, w, h = 1.90, 2.15, 1.55, 4.00

    def draw(sl):
        V.jug(sl, x, y, w, h, 3, 1, minor=2, level=1.5, unit="litres",
              label_size=15, pointer=True)
        return [
            capture(sl, lambda: (
                step_chip(sl, 5.20, 2.25, "Step 1"),
                textbox(sl, 6.70, 2.32, 5.80, 0.80,
                        "One whole litre, and half a litre more.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 5.20, 3.25, "Step 2"),
                textbox(sl, 6.70, 3.32, 5.80, 0.80,
                        "Half a litre is 500 mL, so 1 L 500 mL.", size=19,
                        color=BLACK),
                V.tenths_bar(sl, 5.20, 4.20, 6.60, 0.52, 5,
                             label="one litre = ten strips of 100 mL"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 5.20, 5.20, "Step 3"),
                textbox(sl, 6.70, 5.27, 5.80, 0.80,
                        "Five strips out of ten is 0.5, so we can write 1.5 L.",
                        size=19, color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(
                sl, 5.20, 6.15, 7.30, "1 L 500 mL  =  1.5 L", size=28)),
        ]

    return built(prs, "Watch me: read it two ways", "teacher", draw, [
        "SAY:",
        "- Watch me read this jug both ways.",
        "- First, mixed units. There is one whole litre, and then half a litre",
        "  more.",
        "- Half a litre is five hundred millilitres, so I write 1 L 500 mL.",
        "- Now the decimal. Picture the litre cut into ten strips of a hundred.",
        "- Five strips out of ten is a half, and we write a half as 0.5.",
        "- So the same jug is 1.5 litres.",
        "",
        "DO:",
        "- Point to the jug, then to the five shaded strips, then say both",
        "  readings out loud.",
        "",
        "CLICK 1 - one whole litre and a half.",
        "CLICK 2 - the mixed-unit reading and the tenths bar.",
        "CLICK 3 - the decimal reading.",
        "CLICK 4 - the two ways side by side.",
        "",
        "TEACHER NOTES:",
        "Say both forms every single time. The words come first, the notation",
        "second - 'one and a half litres' then 'one point five litres'.",
    ], prompt="Same jug, two readings. How do we write each one?")


def i_do_2(prs):
    ay, w, h = 3.10, 1.35, 2.85

    def draw(sl):
        V.jug(sl, 6.90, ay, w, h, 1000, 200, minor=2, level=900, unit="mL",
              label_size=11, pointer=True)
        textbox(sl, 6.20, ay + h + 0.44, w + 1.40, 0.34, "Container B", size=16,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.jug(sl, 10.40, ay, w, h, 1000, 200, minor=2, level=600, unit="mL",
              label_size=11, pointer=True)
        textbox(sl, 9.70, ay + h + 0.44, w + 1.40, 0.34, "Container C", size=16,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.25, "Step 1"),
                textbox(sl, 2.45, 2.32, 3.30, 0.80,
                        "Pick a jug that is big enough, but not huge.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.30, "Step 2"),
                textbox(sl, 2.45, 3.37, 3.30, 0.80,
                        "Read BOTH jugs before you decide anything.", size=19,
                        color=BLACK),
                textbox(sl, 6.20, 2.40, w + 1.40, 0.42, "900 mL", size=22,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER),
                textbox(sl, 9.70, 2.40, w + 1.40, 0.42, "600 mL", size=22,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.35, "Step 3"),
                textbox(sl, 2.45, 4.42, 3.30, 0.80,
                        "Now compare the two numbers.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.35, 5.00,
                                "900 is more than 600", size=24),
                V.rule_banner(sl, 0.95, 6.20, 5.00,
                              "B has more capacity than C.", size=19),
            )),
        ]

    return built(prs, "Watch me: read both, then compare", "teacher", draw, [
        "SAY:",
        "- Now comparing. First, pick a sensible jug - big enough to hold it all,",
        "  but not so big the water barely shows.",
        "- Then read BOTH containers before you decide anything.",
        "- Container B reads nine hundred millilitres. Container C reads six",
        "  hundred.",
        "- Nine hundred is more than six hundred, so B has more capacity than C.",
        "",
        "DO:",
        "- Use the full sentence frame out loud: B has more capacity than C.",
        "",
        "CLICK 1 - choose a sensible jug.",
        "CLICK 2 - read both.",
        "CLICK 3 - compare the numbers.",
        "CLICK 4 - the answer in a full sentence.",
        "",
        "MISCONCEPTION:",
        "Students compare the containers by how tall they look instead of the",
        "readings. Read both numbers, then compare the numbers.",
    ], prompt="Two containers. What do we do before we can compare them?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        for index, (label, text) in enumerate((("A", "2 L 5 mL"),
                                               ("B", "2 L 50 mL"),
                                               ("C", "2 L 500 mL"))):
            ox = 1.30 + index * 3.75
            V.option_card(sl, ox, 2.20, 3.40, 0.95, label)
            textbox(sl, ox + 0.72, 2.33, 2.55, 0.70, text, size=24, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        return [
            capture(sl, lambda: (
                V.tenths_bar(sl, 3.20, 3.55, 6.90, 0.55, 5,
                             label="one litre cut into ten strips of 100 mL"),
            )),
            capture(sl, lambda: textbox(
                sl, 1.30, 4.55, 11.40, 0.44,
                "Half the litre is five strips. Five strips is 500 mL.", size=21,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: (
                V.answer_banner(sl, 8.80, 2.20, 3.40, "2 L 500 mL", size=22,
                                h=0.95),
                icon(sl, "tick", 5.70, 4.98, 0.60),
                textbox(sl, 6.70, 5.00, 4.80, 0.40, "so 2.5 L = 2 L 500 mL",
                        size=20, bold=True, color=GREEN,
                        anchor=MSO_ANCHOR.MIDDLE),
            )),
        ]

    return hinge(
        prs,
        "Which is the same as 2.5 litres?",
        "Show me A, B or C. Think about what the .5 is worth.",
        draw,
        "Reading the .5 as 5 mL or 50 mL",
        "The digit after the point is a 5, so students match it to a 5 in the "
        "millilitres and choose 2 L 5 mL - or hedge and pick 50. But the .5 does "
        "not mean five millilitres; it means five tenths of a litre. A litre cut "
        "into ten strips gives strips of 100 mL, so five of them is 500 mL. Send "
        "them back to the tenths bar and count the shaded strips.",
        [
            "SAY:",
            "- Hinge question. Which of these is the same as two point five",
            "  litres?",
            "- A is 2 L 5 mL. B is 2 L 50 mL. C is 2 L 500 mL.",
            "- Show me A, B or C on your whiteboard.",
            "",
            "DO:",
            "- 15 seconds thinking time, then show me boards.",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - a litre cut into ten strips.",
            "CLICK 2 - half of it is five strips, which is 500 mL.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more show C. Move to the We Do.",
            "PIVOT if A or B is common - the .5 is being read as a millilitre",
            "count. Use the optional re-teach slide that follows, then re-check",
            "with 3 L 500 mL as a decimal.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.tenths_bar(sl, 1.80, 2.35, 9.70, 0.62, 10,
                     label="one whole litre  =  ten strips of 100 mL")
        V.tenths_bar(sl, 1.80, 3.75, 9.70, 0.62, 5,
                     label="half a litre  =  five strips  =  500 mL")
        V.equals_row(sl, 1.80, 5.05, 9.70, "5 strips out of 10", "0.5 L",
                     size=26)
        textbox(sl, 1.80, 5.75, 9.70, 0.42,
                "Think like money: half a dollar is 50 cents, written 0.50.",
                size=19, color=BLACK, align=PP_ALIGN.CENTER)
        V.rule_banner(sl, 2.40, 6.25, 8.50,
                      "The half always goes AFTER the point.", size=20)
        textbox(sl, 0.95, 6.98, 11.40, 0.40,
                "Re-check together: write 3 L 500 mL as a decimal.", size=20,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "A litre split into ten",
                   "Cut one litre into ten strips and count how many make a half.",
                   draw, [
                       "SAY:",
                       "- Picture one whole litre cut into ten equal strips. Each",
                       "  strip is one hundred millilitres.",
                       "- Now shade half of them. Five strips.",
                       "- Five strips is five hundred millilitres, and five out of",
                       "  ten is written 0.5.",
                       "- Think like money: half a dollar is fifty cents, written",
                       "  nought point five zero. The half always goes after the",
                       "  point.",
                       "",
                       "DO:",
                       "- Count the ten strips out loud, then shade five.",
                       "- Re-check with 3 L 500 mL before you move on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    ay, w, h = 2.35, 1.35, 2.85

    def draw(sl):
        V.jug(sl, 1.90, ay, w, h, 1000, 200, minor=2, level=400, unit="mL",
              label_size=11, pointer=True)
        textbox(sl, 1.20, ay + h + 0.92, w + 1.40, 0.34, "Container P", size=16,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        parts = V.jug(sl, 5.40, ay, w, h, 1000, 200, minor=2, level=700,
                      unit="mL", label_size=11, pointer=True)
        textbox(sl, 4.70, ay + h + 0.92, w + 1.40, 0.34, "Container Q", size=16,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 1.20, ay + h + 0.44, w + 1.40, 0.42, "400 mL", size=22,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: textbox(
                sl, 4.70, ay + h + 0.44, w + 1.40, 0.42, "____ mL", size=22,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)) + parts["water"],
            capture(sl, lambda: textbox(
                sl, 8.30, 2.60, 4.30, 0.42, "700 mL", size=24, bold=True,
                color=BLUE)),
            capture(sl, lambda: (
                textbox(sl, 8.30, 3.50, 4.30, 1.10,
                        "Container ____ has more capacity than Container ____ .",
                        size=20, color=BLACK),
                V.answer_banner(sl, 8.30, 4.80, 4.30,
                                "Q has more than P", size=24),
            )),
        ]

    return built(prs, "Together: read both, then compare", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. Container P is done - it reads four hundred",
        "  millilitres.",
        "- Read Container Q. What does it say?",
        "- Now finish the sentence: Container blank has more capacity than",
        "  Container blank.",
        "",
        "DO:",
        "- 90 seconds with a partner, then cold call two pairs.",
        "- Insist on the full sentence, not just the letter.",
        "",
        "CLICK 1 - the water in Q.",
        "CLICK 2 - the reading.",
        "CLICK 3 - the sentence frame and the answer.",
        "",
        "WATCH FOR:",
        "- Pairs who say Q because the jug looks fuller. Ask them for both",
        "  numbers first.",
    ], prompt="With your partner: read Q, then finish the sentence.",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        for index, text in enumerate(("1 L", "350 mL", "800 mL")):
            ox = 2.20 + index * 3.05
            V.object_card(sl, ox, 2.20, 2.60, 0.85, text, label_size=24)
        return [
            capture(sl, lambda: (
                textbox(sl, 0.95, 3.35, 11.45, 0.44,
                        "They are not all in the same unit yet. 1 L = 1000 mL.",
                        size=21, bold=True, color=RED, align=PP_ALIGN.CENTER),
                textbox(sl, 2.20, 3.95, 2.60, 0.42, "1000 mL", size=20,
                        bold=True, color=RED, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: V.order_row(
                sl, 2.20, 4.32, 8.70, ["350 mL", "800 mL", "1 L"], h=0.72,
                size=20, ends=("least", "most"))),
            capture(sl, lambda: icon(sl, "tick", 11.30, 4.38, 0.66)),
        ]

    return hinge(
        prs,
        "Order these from least to most",
        "1 L,  350 mL,  800 mL. Write the order on your whiteboard.",
        draw,
        "Ordering by the bare number and ignoring the unit",
        "Read as plain numbers, 1 looks smallest and 800 looks biggest, so the "
        "order comes out as 1 L, 350 mL, 800 mL - exactly backwards at one end. "
        "The numbers cannot be compared until they are in the same unit. Convert "
        "the litres to millilitres first: 1 L is 1000 mL, which is the LARGEST "
        "of the three, not the smallest.",
        [
            "SAY:",
            "- Hinge question. Put these three in order, least to most.",
            "- One litre, three hundred and fifty millilitres, eight hundred",
            "  millilitres.",
            "- Careful - look at the units before you order anything.",
            "",
            "DO:",
            "- 30 seconds, then show me boards.",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - the units do not match, so convert.",
            "CLICK 2 - the order.",
            "CLICK 3 - the tick.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 350 mL, 800 mL, 1 L.",
            "PIVOT if 1 L is placed first - the unit is being ignored. Use the",
            "optional re-teach slide that follows, then re-check with 2 L,",
            "900 mL and 1500 mL.",
        ],
        icon_name="thumb")


def reteach_2(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.20, 11.40, 0.44,
                "Step 1: change every amount into the SAME unit.", size=22,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        for index, (before, after) in enumerate((("1 L", "1000 mL"),
                                                 ("350 mL", "350 mL"),
                                                 ("800 mL", "800 mL"))):
            ox = 2.20 + index * 3.05
            V.object_card(sl, ox, 2.85, 2.60, 0.70, before, label_size=20)
            textbox(sl, ox, 3.62, 2.60, 0.36, "becomes", size=14, color=CHALK,
                    align=PP_ALIGN.CENTER)
            V.object_card(sl, ox, 4.00, 2.60, 0.70, after, label_size=20,
                          fill=V.PALE_GREEN, line=GREEN)
        textbox(sl, 0.95, 4.95, 11.40, 0.44,
                "Step 2: now the numbers can be lined up smallest to largest.",
                size=22, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.order_row(sl, 2.20, 5.55, 8.70, ["350 mL", "800 mL", "1000 mL"],
                    h=0.68, size=19, ends=("least", "most"))
        textbox(sl, 0.95, 6.70, 11.40, 0.40,
                "Re-check together: order 2 L, 900 mL and 1500 mL from least to "
                "most.", size=20, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Same unit before ordering",
                   "You cannot compare litres with millilitres until they match.",
                   draw, [
                       "SAY:",
                       "- When the units are mixed, change them all to the same",
                       "  unit first.",
                       "- One litre is one thousand millilitres. Now every amount",
                       "  is in millilitres.",
                       "- Three hundred and fifty, eight hundred, one thousand.",
                       "- Now they line up smallest to largest.",
                       "",
                       "DO:",
                       "- Write 1 L = 1000 mL on the board and leave it there.",
                       "- Re-check before you move on.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "Write it both ways", size=20,
            bold=True, color=BLACK)
    V.jug(sl, x + 0.55, y + 0.44, 1.00, 1.85, 2, 1, minor=2, level=1.5,
          unit=None, label_size=11, handle=False, pointer=True)
    V.tenths_bar(sl, x + 2.35, y + 0.92, 2.30, 0.34, 5)
    textbox(sl, x + 2.35, y + 1.32, 2.30, 0.30, "5 of 10 strips", size=13,
            color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 2.38, 4.45, 0.34, "1 L 500 mL", size=20,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 2.74, 4.45, 0.30, "and the same amount is", size=14,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.85, y + 3.06, 3.25, "1.5 L", size=22, h=0.52)


YOU_DO = dict(
    you_do_title="Your turn: both ways, then compare and order",
    you_do_steps=["First: read each jug in mixed units.",
                  "Next: write it as a decimal.",
                  "Then: compare and order."],
    you_do_columns=[
        ("mild", "Mild", ["Write both ways x3", "Order 3"],
         "Enabling Scaffold - the strips are drawn."),
        ("warm", "Warm", ["Both ways x4", "Compare 2", "Order 4"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Order mixed units", "Justify each step"],
         "Extension - converting and reasoning."),
    ],
    you_do_callout="1 L = 1000 mL. Same unit before you compare.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Read each jug in mixed units first, then write the same amount as a",
        "  decimal.",
        "- When you order, put everything in the same unit before you compare.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you",
        "  and do the first jug together.",
        "- Circulate and check the conversion is written before any ordering.",
        "",
        "WATCH FOR:",
        "- Orders that put 1 L first. The unit has not been converted.",
    ],
)


SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Capacity: Litres and Millilitres Together",
    header_notes=[
        "SAY:",
        "- Our last capacity lesson. Today we pull the week together.",
        "- We write the same amount two ways, then compare and order.",
        "",
        "TEACHER NOTES:",
        "Week 9 Session 3 of 3. This session covers two source lessons: reading",
        "and writing mixed units and decimals, then comparing and ordering.",
        "Have 2 to 3 measuring jugs of different sizes and a few containers ready",
        "for the hands-on ordering task, plus the 1 L carton as the conversion",
        "anchor.",
    ],
    review_focus="Subtraction: Split the Place Value",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Subtracting from a round number.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Splitting off a chunk just bigger than what you are",
        "taking away keeps every step mental.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Two Ways to Say It",
    launch_materials="A 1 L carton, a 2 L jug, and 3 containers to order",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- Have a 1 L carton and a 2 L jug at the front so you can pour one and",
        "  a half litres in front of the class.",
        "- Print all three sheets before the lesson.",
    ],
    launch=launch,
    intention="We are learning to write capacity two ways, then compare and "
              "order.",
    criteria=["I can read a capacity as litres and millilitres, like 1 L 500 mL.",
              "I can write the same capacity as a decimal, like 1.5 L.",
              "I can compare and order capacities from least to most."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is the mixed-unit reading. The second is the decimal",
        "and is what the first hinge checks. The third brings the unit together",
        "and is what the second hinge checks.",
    ],
    word_a="Mixed units",
    word_b="Decimal",
    mini_a=mini_mixed,
    mini_b=mini_decimal,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_mixed,
    vocab_b=vocab_decimal,
    explore_title="Two Ways to Write It, Then Compare",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
        "- Set out the containers for the ordering task now.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Show how you know.",
    exit_questions=("A jug shows 1 litre and 500 millilitres. Write that amount "
                    "as a decimal in litres.",
                    "Order these from least to most: 1 L, 350 mL, 800 mL."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task of the unit, on your whiteboard.",
        "- Two questions. Show how you know on both.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 1.5 L. And 350 mL, 800 mL, 1 L - the litre has to be converted",
        "to 1000 mL before it can be placed.",
        "This is your end-of-unit evidence for capacity. Note anyone still",
        "reading .5 as 5 mL, or ordering without converting.",
        "",
        "WATCH FOR:",
        "- Answers of 1.500 L or 1.5 mL on the first question.",
        "- Orders beginning with 1 L on the second.",
    ],
    reflect_criteria=["I can read a capacity as litres and millilitres.",
                      "I can write the same capacity as a decimal.",
                      "I can compare and order capacities from least to most."],
    reflect_question="Turn and talk: one thing you can do with a measuring jug "
                     "now that you could not at the start of the week.",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now think back over the whole week, not just today.",
        "- Turn and tell your partner one thing you can do with a measuring jug",
        "  now that you could not at the start of the week.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take three or four partner answers to finish the unit.",
        "",
        "TEACHER NOTES:",
        "End-of-unit reflection. Note anyone still shaky on reading between the",
        "marks - that is the skill worth revisiting in a future Daily Review.",
    ],
    **YOU_DO
)
