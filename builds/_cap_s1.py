"""Week 9, Session 1 - Litres, Millilitres and the Jug Scale (Year 3/4).

Folds source lessons 1 and 2: choose the unit and estimate with a benchmark,
then read a measuring jug when the water sits on a labelled line.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, step_chip, textbox,
    vocab_card,
)
import _cap_vis as V
from _cap_common import built, hinge, reteach

SESSION = 1


# ======================================================================================
# Daily Review - reading mass scales
# ======================================================================================

def _dial_review(prs, title, prompt, icon_name, lo, hi, major, value, unit,
                 answer, note_lines, step_one, step_two, minor=0, decimals=0):
    cx, cy, r = 3.40, 4.20, 1.90

    def draw(sl):
        V.dial(sl, cx, cy, r, lo, hi, major, value=value, unit=unit, minor=minor,
               decimals=decimals)
        return [
            capture(sl, lambda: (
                step_chip(sl, 6.40, 2.30, "Step 1"),
                textbox(sl, 7.90, 2.37, 4.50, 0.80, step_one, size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 6.40, 3.35, "Step 2"),
                textbox(sl, 7.90, 3.42, 4.50, 0.80, step_two, size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.40, 4.50, 6.00, answer, size=30),
                V.rule_banner(sl, 6.40, 5.40, 6.00,
                              "Unit first. Then one mark. Then the needle.",
                              size=19),
            )),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def dr_model(prs):
    return _dial_review(
        prs, "Daily Review: read the scale", "Find the unit, then follow the "
        "needle out to its mark.", "teacher",
        0, 1000, 250, 500, "grams (g)", "The scale reads 500 g",
        [
            "SAY:",
            "- Daily Review. Reading a mass scale, back from our last unit.",
            "- Watch me. First job on any scale: find the unit. This one says",
            "  grams.",
            "- Second job: what is one mark worth? The labels go 0, 250, 500 - so",
            "  one mark is 250 grams.",
            "- Now follow the needle out. It lands on 500.",
            "",
            "DO:",
            "- Point to the unit label, then to two marks, then to the needle.",
            "",
            "CLICK 1 - the unit and the mark value.",
            "CLICK 2 - following the needle out.",
            "CLICK 3 - the reading, and the routine we reuse on jugs today.",
            "",
            "TEACHER NOTES:",
            "This is deliberate: a measuring jug is the same scale stood upright.",
            "Say that link out loud - it makes today's new work feel familiar.",
        ],
        "The unit is grams. The labels go up in 250 g.",
        "The needle points to the 500 mark.")


def dr_turn_a(prs):
    return _dial_review(
        prs, "Your turn: read the scale", "Write the reading with its unit on "
        "your whiteboard.", "whiteboard",
        0, 1000, 250, 750, "grams (g)", "It reads 750 g",
        [
            "SAY:",
            "- Your turn on your whiteboard. Same two jobs.",
            "- Find the unit, then the value of one mark, then read the needle.",
            "",
            "DO:",
            "- 45 seconds, then chin it. Scan the room before you click.",
            "",
            "CLICK 1 - the unit and the mark value.",
            "CLICK 2 - following the needle out.",
            "CLICK 3 - the reading.",
            "",
            "WATCH FOR:",
            "- Boards showing 3, the mark's position rather than its value.",
        ],
        "The unit is grams, and one mark is 250 g.",
        "The needle is on the third mark past 0.")


def dr_turn_b(prs):
    return _dial_review(
        prs, "Your turn: watch the unit", "Careful - this scale is not in grams.",
        "whiteboard",
        0, 5, 1, 3, "kilograms (kg)", "It reads 3 kg",
        [
            "SAY:",
            "- One more, and this one has a trap in it.",
            "- Look at the unit before you read anything.",
            "",
            "DO:",
            "- 45 seconds, then chin it.",
            "",
            "CLICK 1 - the unit is kilograms this time.",
            "CLICK 2 - following the needle out.",
            "CLICK 3 - the reading.",
            "",
            "WATCH FOR:",
            "- Boards showing 3 g. The number was read but the unit was not.",
        ],
        "This scale is in KILOGRAMS, and one mark is 1 kg.",
        "The needle points to the 3 mark.")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 827 ÷ 6",
    icon_name="teacher",
    divisor="6",
    digits=["8", "2", "7"],
    quotient=["1", "3", "7"],
    steps=[
        dict(q=(0, "1"),
             text="8 hundreds divided by 6 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="Rename them into the tens column. 20 tens and 2 tens is 22 tens."),
        dict(q=(1, "3"),
             text="22 tens divided by 6 is 3 tens. 4 tens are left over."),
        dict(rn=(2, "4"), flag="4 tens become 40 ones",
             text="Rename them into the ones column. 40 ones and 7 ones is 47 ones."),
        dict(q=(2, "7"), rem=(3, "5"),
             text="47 ones divided by 6 is 7 ones, with 5 ones left over."),
    ],
    answer="827 ÷ 6 = 137 r 5",
    check="Check: 137 x 6 = 822, and 822 + 5 = 827",
    note_lines=[
        "SAY:",
        "- Watch me. 827 shared into 6 equal groups.",
        "- H, T and O sit over the dividend so I always know which unit I am in.",
        "- Start on the left, in the hundreds.",
        "- Whatever is left over gets RENAMED into the next column.",
        "",
        "CLICK 1 - 8 hundreds divided by 6 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so the tens column holds 22.",
        "CLICK 3 - 22 tens divided by 6 is 3 tens, 4 tens left.",
        "CLICK 4 - rename 4 tens as 40 ones, so the ones column holds 47.",
        "CLICK 5 - 47 ones divided by 6 is 7 ones, remainder 5.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. The digit does not move sideways - it changes",
        "unit. 1 hundred becomes 10 tens; 1 ten becomes 10 ones.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 594 ÷ 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["5", "9", "4"],
    quotient=["1", "4", "8"],
    steps=[
        dict(q=(0, "1"),
             text="5 hundreds divided by 4 is 1 hundred. 1 hundred is left over."),
        dict(rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="10 tens and 9 tens is 19 tens."),
        dict(q=(1, "4"),
             text="19 tens divided by 4 is 4 tens. 3 tens are left over."),
        dict(rn=(2, "3"), flag="3 tens become 30 ones",
             text="30 ones and 4 ones is 34 ones."),
        dict(q=(2, "8"), rem=(3, "2"),
             text="34 ones divided by 4 is 8 ones, with 2 ones left over."),
    ],
    answer="594 ÷ 4 = 148 r 2",
    check="Check: 148 x 4 = 592, and 592 + 2 = 594",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 594 shared into 4 equal groups.",
        "- Set out the division bracket and write H, T, O on top.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click anything.",
        "",
        "CLICK 1 - 5 hundreds divided by 4 is 1 hundred, 1 hundred left.",
        "CLICK 2 - rename 1 hundred as 10 tens, so tens holds 19.",
        "CLICK 3 - 19 tens divided by 4 is 4 tens, 3 tens left.",
        "CLICK 4 - rename 3 tens as 30 ones, so ones holds 34.",
        "CLICK 5 - 34 ones divided by 4 is 8 ones, remainder 2.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards with no small renamed digit. Ask them where the leftover went.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="6",
        digits=["8", "2", "7"],
        quotient=["1", "3", "7"],
        renames={1: "2", 2: "4"},
        remainder="5",
        answer="827 ÷ 6 = 137 r 5",
        hints=["8 hundreds divided by 6 is 1 hundred, 2 left over.",
               "Rename 2 hundreds as 20 tens, so tens holds 22.",
               "Rename 4 tens as 40 ones, so ones holds 47."],
    ),
    questions=[
        ("484 ÷ 2", "242"),
        ("675 ÷ 5", "135"),
        ("918 ÷ 6", "153"),
        ("734 ÷ 4", "183 r 2"),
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
        "- Question 1 needs no renaming at all. Questions 2 to 4 do.",
        "- Question 4 is the only one with a remainder.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.spoon(sl, 3.30, 3.20, 2.00, label="a teaspoon", size=17),
                textbox(sl, 5.90, 2.95, 1.30, 0.60, "or", size=26, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE),
                V.bucket(sl, 7.90, 2.35, 2.30, 1.90, label="a bucket", size=17),
            )),
            capture(sl, lambda: V.answer_banner(
                sl, 3.20, 4.90, 7.00, "The bucket holds more.", size=28)),
            capture(sl, lambda: V.rule_banner(
                sl, 3.20, 5.80, 7.00,
                "How much a container holds is its CAPACITY.", size=21)),
        ]

    return built(prs, "Which one holds more?", "whiteboard", draw, [
        "SAY:",
        "- Look at these two containers - a teaspoon and a bucket.",
        "- Which one holds more water? Write your answer on your whiteboard.",
        "- Everybody knows the bucket. But HOW MUCH more? That needs a number,",
        "  and a number needs a unit.",
        "- How much a container holds is called its capacity.",
        "",
        "DO:",
        "- Hold up a real spoon and a bucket if you have them.",
        "- Take whiteboard answers before you click the second time.",
        "",
        "CLICK 1 - the two containers.",
        "CLICK 2 - the answer everyone knows.",
        "CLICK 3 - the word for today.",
        "",
        "WATCH FOR:",
        "- Students who say the bucket straight away. Push them: how much more?",
        "  That is the question the whole unit answers.",
    ], prompt="Write your answer on your whiteboard.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_millilitre(sl, cx, cy, cw, ch):
    textbox(sl, cx - 2.00, cy + 0.44, 1.20, 1.00, "mL", size=52, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    V.spoon(sl, cx - 0.30, cy + 0.86, 1.30, label="teaspoon  5 mL", size=13)
    V.bottle(sl, cx + 1.05, cy + 0.40, 0.85, 1.30, cap="600", size=12,
             label="bottle  600 mL")
    textbox(sl, cx - 2.00, cy + 2.06, 4.00, 0.34, "the small unit", size=15,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_litre(sl, cx, cy, cw, ch):
    textbox(sl, cx - 2.00, cy + 0.44, 1.20, 1.00, "L", size=52, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    V.carton(sl, cx - 0.55, cy + 0.40, 1.00, 1.30, cap="1 L", size=12,
             label="milk carton")
    V.bucket(sl, cx + 0.85, cy + 0.40, 1.35, 1.30, cap="10 L", size=12,
             label="bucket")
    textbox(sl, cx - 2.00, cy + 2.06, 4.00, 0.34, "the big unit - 1 L = 1000 mL",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two units of capacity today. Millilitre, and we write it m L.",
    "- Litre, and we write it with a capital L.",
    "- Say them with me. A teaspoon is about 5 millilitres.",
    "- A milk carton is 1 litre, and 1 litre is 1000 millilitres.",
    "",
    "DO:",
    "- Hold up a teaspoon for millilitre, then the 1 L carton for litre.",
    "- Choral response on each word, twice.",
    "",
    "TEACHER NOTES:",
    "Stress the LITRE inside milli-LITRE so it is not muddled with millimetre or",
    "milligram. Point at the letters as you say it.",
]


def vocab_millilitre(prs):
    def example(sl, x, y):
        V.spoon(sl, x + 0.85, y + 0.45, 1.30, label="teaspoon  5 mL", size=13)
        V.cup(sl, x + 1.90, y + 0.10, 0.80, 0.72, cap="20", size=11,
              label="medicine cup")
        V.bottle(sl, x + 3.30, y + 0.05, 0.95, 1.35, cap="600", size=12,
                 label="drink bottle")
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.34,
                "Small amounts you could sip.", size=16, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.bucket(sl, x + 0.90, y + 0.10, 1.90, 1.35, cap="10 000 mL", size=12,
                 label="a bucket in mL")
        textbox(sl, x + 3.05, y + 0.35, 2.10, 1.00,
                "Correct, but nobody says it. Ten thousand is a clumsy number.",
                size=15, color=RED)
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.34,
                "Too big for millilitres - use litres.", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Millilitre (mL)",
        "The small unit of capacity. We use millilitres for small amounts.",
        ["A teaspoon is about 5 mL.", "A drink bottle is about 600 mL."],
        ["A bucket in millilitres", "gives a silly-huge number."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Millilitre. Say it with me. We write it m L, small m, small L.",
            "- A millilitre is a tiny amount, so we use it for small containers.",
            "- A teaspoon is about 5 millilitres. A medicine cup is about 20.",
            "- Your drink bottle is about 600 millilitres.",
            "- You could write a bucket in millilitres, but ten thousand is a",
            "  clumsy number to say.",
            "",
            "DO:",
            "- Pass a teaspoon and a medicine cup around while you say the",
            "  benchmarks.",
            "",
            "WATCH FOR:",
            "- Students who say millimetre. Point at the LITRE inside the word.",
        ])


def vocab_litre(prs):
    def example(sl, x, y):
        V.carton(sl, x + 0.55, y + 0.05, 1.05, 1.35, cap="1 L", size=12,
                 label="milk carton")
        V.bottle(sl, x + 2.10, y + 0.05, 1.05, 1.35, cap="2 L", size=12,
                 label="juice bottle")
        V.bucket(sl, x + 3.55, y + 0.05, 1.50, 1.35, cap="10 L", size=12,
                 label="bucket")
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.34,
                "Large amounts you carry.", size=16, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.spoon(sl, x + 1.20, y + 0.55, 1.50, label="a teaspoon in L", size=13)
        textbox(sl, x + 2.60, y + 0.35, 2.50, 1.00,
                "0.005 L. Correct, but nobody can picture it. Use millilitres.",
                size=15, color=RED)
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.34,
                "Too small for litres - use millilitres.", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Litre (L)",
        "The big unit of capacity. One litre is the same as 1000 millilitres.",
        ["A milk carton is 1 L.", "A bucket is about 10 L."],
        ["A teaspoon in litres", "is far too small to picture."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Litre. Say it with me. We write it with a capital L.",
            "- One litre is 1000 millilitres. Say that with me too.",
            "- We use litres for the big amounts: a milk carton, a juice bottle,",
            "  a bucket.",
            "- We would not use litres for a teaspoon - the number gets tiny.",
            "",
            "DO:",
            "- Hold up the 1 L carton. Pour it into the 2 L bottle so they see it",
            "  is half.",
            "",
            "WATCH FOR:",
            "- Students who can recite 1 L = 1000 mL. It returns every session.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 3.40, 0.80,
                        "Small amounts use millilitres.", size=19, color=BLACK),
                V.spoon(sl, 7.30, 2.75, 1.40, label="teaspoon  5 mL", size=13),
                V.cup(sl, 8.60, 2.35, 0.85, 0.80, cap="20", size=11,
                      label="cup  20 mL"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.20, "Step 2"),
                textbox(sl, 2.45, 3.27, 3.40, 0.80,
                        "Your drink bottle is about 600 mL.", size=19,
                        color=BLACK),
                V.bottle(sl, 10.20, 2.15, 1.05, 1.50, cap="600", size=12,
                         label="bottle  600 mL"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.20, "Step 3"),
                textbox(sl, 2.45, 4.27, 3.40, 0.80,
                        "Large amounts use litres.", size=19, color=BLACK),
                V.carton(sl, 7.10, 4.35, 1.10, 1.45, cap="1 L", size=12,
                         label="milk carton"),
                V.bottle(sl, 8.85, 4.35, 1.15, 1.45, cap="2 L", size=12,
                         label="juice bottle"),
                V.bucket(sl, 10.65, 4.35, 1.70, 1.45, cap="10 L", size=12,
                         label="bucket"),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.25, 5.30, "1 L  =  1000 mL", size=28),
                V.rule_banner(sl, 0.95, 6.12, 5.30,
                              "Sip it? Think mL. Carry it? Think L.", size=19),
            )),
        ]

    return built(prs, "Watch me: millilitres for small, litres for large",
                 "teacher", draw, [
                     "SAY:",
                     "- Capacity is how much a container holds.",
                     "- For small amounts we use millilitres. A teaspoon is about",
                     "  5 mL. A medicine cup is about 20 mL.",
                     "- Your drink bottle is about 600 mL - that is our best",
                     "  everyday benchmark.",
                     "- For large amounts we use litres. A milk carton is 1 L, a",
                     "  juice bottle 2 L, a bucket about 10 L.",
                     "- And one litre is one thousand millilitres.",
                     "",
                     "DO:",
                     "- Hold up each real container as it appears on screen.",
                     "",
                     "CLICK 1 - the small benchmarks.",
                     "CLICK 2 - the drink bottle.",
                     "CLICK 3 - the large benchmarks.",
                     "CLICK 4 - the conversion, and the rule of thumb.",
                     "",
                     "MISCONCEPTION:",
                     "Some students judge by height: a tall thin bottle looks like",
                     "it holds more than a short wide tub. Stand a 600 mL bottle",
                     "beside a 1 L tub and pour one into the other.",
                 ], prompt="Which unit fits: the small one, or the big one?")


def i_do_2(prs):
    x, y, w, h = 8.90, 2.10, 1.70, 4.15

    def draw(sl):
        parts = V.jug(sl, x, y, w, h, 1000, 200, level=600, unit="mL",
                      pointer=True)
        level_y = V.jug_y(y, h, 0, 1000, 600)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.25, "Step 1"),
                textbox(sl, 2.45, 2.32, 3.60, 0.80,
                        "Stand the jug on a flat table, not in your hand.",
                        size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.30, "Step 2"),
                textbox(sl, 2.45, 3.37, 3.60, 0.80,
                        "Get your eyes level with the water.", size=19,
                        color=BLACK),
                V._line(sl, 6.55, level_y, x - 0.98, level_y, color=RED,
                        width=2.0),
                textbox(sl, 6.30, level_y - 0.42, 2.20, 0.34, "eyes level here",
                        size=15, bold=True, color=RED),
            )) + parts["water"],
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.35, "Step 3"),
                textbox(sl, 2.45, 4.42, 3.60, 0.80,
                        "Trace the top of the water across to the number.",
                        size=19, color=BLACK),
            )) + parts["pointer"],
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.35, 5.30, "600 mL", size=32),
                V.rule_banner(sl, 0.95, 6.20, 5.30,
                              "Flat table. Eyes level. Trace across.", size=19),
            )),
        ]

    sl = built(prs, "Watch me: read the jug", "teacher", draw, [
        "SAY:",
        "- Now we measure exactly, instead of estimating.",
        "- First, stand the jug on a flat table. Not in your hand - a tilted jug",
        "  slants the water and you cannot read it.",
        "- Second, crouch down so your eyes are level with the water. Looking down",
        "  from above gives the wrong reading.",
        "- Third, find the top of the water and trace straight across to the",
        "  number. It lines up with 600.",
        "- The capacity is 600 millilitres.",
        "",
        "DO:",
        "- Put a real jug on the table. Crouch to eye level and point.",
        "- Tilt it on purpose so the class sees the water slant.",
        "",
        "CLICK 1 - flat table.",
        "CLICK 2 - eyes level, and the water.",
        "CLICK 3 - trace across to the number.",
        "CLICK 4 - the reading, and the three-step routine.",
        "",
        "TEACHER NOTES:",
        "A jug scale is the mass scale from last unit stood upright. Say that -",
        "students who could read a dial can already read this.",
    ], prompt="A jug is a number line standing up. Where does the water sit?")
    return sl


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        V.bottle(sl, 1.40, 2.15, 1.30, 2.00, cap="?", size=14,
                 label="a school drink bottle")
        for index, (label, text) in enumerate((("A", "6 mL"), ("B", "600 mL"),
                                               ("C", "6 L"))):
            ox = 4.10 + index * 2.80
            V.option_card(sl, ox, 2.15, 2.45, 0.95, label)
            textbox(sl, ox + 0.68, 2.28, 1.62, 0.70, text, size=24, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        return [
            capture(sl, lambda: (
                V.spoon(sl, 5.30, 3.95, 1.30, label="6 mL is about a teaspoon",
                        size=13),
                V.bucket(sl, 10.05, 3.45, 1.55, 1.15, cap="6 L", size=12,
                         label="6 L is three juice bottles"),
            )),
            capture(sl, lambda: V.benchmark_tile(
                sl, 1.30, 4.45, 2.50, 0.95, "Our benchmark", "600 mL", None)),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.90, 2.15, 2.45, "600 mL", size=24, h=0.95),
                icon(sl, "tick", 7.78, 3.25, 0.66),
            )),
        ]

    return hinge(
        prs,
        "How much does a drink bottle hold?",
        "Show me A, B or C. Compare it to a benchmark before you choose.",
        draw,
        "Getting the unit right but the number silly",
        "Students often pick the correct unit and then stop thinking, so 6 mL "
        "looks fine because millilitres are 'the small unit'. But 6 mL is barely "
        "a teaspoon, and 6 L is three big juice bottles. The estimate needs BOTH "
        "a sensible unit and a sensible number. Put the 600 mL bottle in their "
        "hand and ask which of the three it actually feels like.",
        [
            "SAY:",
            "- Hinge question. A school drink bottle, like the one on your desk.",
            "- About how much does it hold? A is 6 millilitres, B is 600",
            "  millilitres, C is 6 litres.",
            "- Show me A, B or C on your whiteboard.",
            "",
            "DO:",
            "- 15 seconds thinking time. Say: show me on three, two, one.",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - what 6 mL and 6 L actually look like.",
            "CLICK 2 - our benchmark bottle.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more show B. Move to the We Do.",
            "PIVOT if A or C is common - the number is not being checked against",
            "anything. Use the optional re-teach slide that follows, then",
            "re-check with a can of soft drink.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.bottle(sl, 1.80, 2.30, 1.30, 2.10, cap="600", size=14,
                 label="our benchmark  600 mL")
        textbox(sl, 3.60, 2.85, 1.00, 0.60, "vs", size=24, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        V.cup(sl, 5.10, 2.90, 1.20, 1.10, cap="?", size=13,
              label="the new container")
        V.compare_line(sl, 7.30, 3.30, 5.00,
                       [(0.5, "the 600 mL bottle", GREEN)], label_w=2.40)
        textbox(sl, 7.30, 3.90, 5.00, 0.70,
                "About the same? A bit more? A bit less? Now name a number.",
                size=17, color=BLACK)
        V.rule_banner(sl, 2.40, 5.00, 8.50,
                      "Hold it next to the benchmark before you guess.", size=20)
        textbox(sl, 0.95, 5.80, 11.40, 0.45,
                "Re-check together: a can of soft drink - 4 mL, 400 mL or 4 L?",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Compare to the benchmark",
                   "Do not guess a number cold. Hold it next to something you know.",
                   draw, [
                       "SAY:",
                       "- Let us use the benchmark bottle. Hold it next to the new",
                       "  container.",
                       "- Does the new one look about the same, a bit more, or a",
                       "  bit less?",
                       "- That gives you a sensible estimate, not a guess.",
                       "",
                       "DO:",
                       "- Hold the 600 mL bottle beside a can of soft drink.",
                       "- Re-check on whiteboards before you move on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    ax, ay, w, h = 2.20, 2.30, 1.60, 3.55
    bx = 7.60

    def draw(sl):
        V.jug(sl, ax, ay, w, h, 1000, 200, level=200, unit="mL",
              label_size=12)
        textbox(sl, ax - 0.92, ay + h + 0.42, w + 0.92, 0.34,
                "Done for you: 200 mL", size=17, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)
        parts = V.jug(sl, bx, ay, w, h, 1000, 200, level=800, unit="mL",
                      label_size=12, pointer=True)
        textbox(sl, bx - 0.92, ay + h + 0.42, w + 0.92, 0.34, "Your turn",
                size=17, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                step_chip(sl, 4.30, 2.35, "Step 1"),
                textbox(sl, 4.30, 3.00, 2.90, 0.80,
                        "Find the top of the water.", size=18, color=BLACK),
            )) + parts["water"],
            capture(sl, lambda: (
                step_chip(sl, 4.30, 3.95, "Step 2"),
                textbox(sl, 4.30, 4.60, 2.90, 0.80,
                        "Trace across to the number beside it.", size=18,
                        color=BLACK),
            )) + parts["pointer"],
            capture(sl, lambda: V.answer_banner(
                sl, 9.90, 4.20, 3.10, "800 mL", size=28)),
        ]

    return built(prs, "Together: read the jug", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. The first jug is done - the water is on the 200",
        "  line, so 200 millilitres.",
        "- Now read the second jug. The water sits on a labelled line.",
        "- Write the capacity with its unit.",
        "",
        "DO:",
        "- 90 seconds with a partner, then show me boards.",
        "- Ask one pair to describe how they traced it, not just the answer.",
        "",
        "CLICK 1 - find the top of the water.",
        "CLICK 2 - trace across.",
        "CLICK 3 - the reading.",
        "",
        "WATCH FOR:",
        "- Answers with no unit. Ask: 800 what?",
    ], prompt="With your partner: where does the water sit, and what does it read?",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    ay, w, h = 2.60, 1.55, 2.40
    xs = [1.60, 5.45, 9.30]
    levels = [600, 800, 1000]

    def draw(sl):
        for index, (jx, level) in enumerate(zip(xs, levels)):
            textbox(sl, jx - 0.92, 2.14, w + 0.92, 0.38, "ABC"[index], size=22,
                    bold=True, color=BLUE, align=PP_ALIGN.CENTER)
            V.jug(sl, jx, ay, w, h, 1000, 200, level=level, label_size=11)
        return [
            capture(sl, lambda: [
                textbox(sl, jx - 0.92, ay + h + 0.10, w + 0.92, 0.34,
                        "%d mL" % level, size=18, bold=True, color=BLACK,
                        align=PP_ALIGN.CENTER)
                for jx, level in zip(xs, levels)]),
            capture(sl, lambda: (
                V.ring(sl, xs[2] - 0.50, V.jug_y(ay, h, 0, 1000, 1000), 0.92,
                       0.42),
                textbox(sl, xs[2] + w + 0.50, V.jug_y(ay, h, 0, 1000, 1000) - 0.19,
                        1.60, 0.38, "1 L = 1000 mL", size=15, bold=True,
                        color=GREEN, anchor=MSO_ANCHOR.MIDDLE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 9.30 - 0.92, ay + h + 0.06, w + 0.92,
                                "1000 mL", size=18, h=0.42),
                icon(sl, "tick", 11.60, ay + h + 0.02, 0.62),
            )),
        ]

    return hinge(
        prs,
        "Which jug shows exactly 1 litre?",
        "Read each water level first. Remember 1 L = 1000 mL.",
        draw,
        "Picking the tallest jug instead of reading the water",
        "All three jugs are the same height, so students who judge capacity by "
        "how big the container looks have nothing to go on and pick at random - "
        "or they pick the jug that looks fullest without checking the number. "
        "The height of the jug is not the reading. Trace each water level across "
        "to its number first, then compare the numbers to 1000.",
        [
            "SAY:",
            "- Hinge question. Three jugs: A, B and C.",
            "- Which one shows exactly one litre? Remember, one litre is one",
            "  thousand millilitres.",
            "- Read each water level before you choose. Show me A, B or C.",
            "",
            "DO:",
            "- 15 seconds thinking time, then show me boards.",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - the reading on each jug.",
            "CLICK 2 - the conversion we need.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more show C. Move to the You Do.",
            "PIVOT if the room is split - the levels are not being read. Use the",
            "optional re-teach slide that follows, then re-check with a jug on",
            "the 500 line.",
        ])


def reteach_2(prs):
    def draw(sl):
        V.jug(sl, 2.60, 2.30, 1.30, 3.20, 1000, 200, level=1000, label_size=11)
        textbox(sl, 1.68, 5.60, 2.22, 0.34, "short and full  (mL)", size=15,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.jug(sl, 7.00, 2.30, 1.30, 4.00, 2000, 400, level=1000, label_size=11)
        textbox(sl, 6.08, 6.40, 2.22, 0.34, "tall and half full  (mL)", size=15,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 9.20, 3.20, 3.30, "Both hold 1 L", size=24)
        textbox(sl, 9.20, 4.10, 3.30, 1.10,
                "The jugs are different heights, but the water reads 1000 mL in "
                "both. Read the water, not the jug.", size=17, color=BLACK)
        V.rule_banner(sl, 2.40, 6.88, 8.50,
                      "Trace the water across. Height tells you nothing.",
                      size=19)

    return reteach(prs, "Read the water, not the height",
                   "Two very different jugs. Look at what the water actually says.",
                   draw, [
                       "SAY:",
                       "- Do not judge by how tall the jug is.",
                       "- This short jug is filled right to the top. This tall one",
                       "  is only half full.",
                       "- But trace the water across on both - they each read one",
                       "  thousand millilitres. Both hold one litre.",
                       "- Always trace the water across to the number.",
                       "",
                       "DO:",
                       "- Hold a short full jug beside a tall half-full one.",
                       "- Re-check: the water is on the 500 line. What is that?",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "Read the jug", size=20, bold=True,
            color=BLACK)
    V.jug(sl, x + 1.85, y + 0.46, 1.20, 2.35, 1000, 200, level=400, unit="mL",
          label_size=10)
    textbox(sl, x + 0.25, y + 3.00, 4.45, 0.34,
            "1. Flat table.   2. Eyes level.", size=15, color=RED,
            align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 3.36, 4.45, 0.34,
            "3. Trace the water across.", size=15, color=RED,
            align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.85, y + 3.76, 3.25, "400 mL", size=22, h=0.56)


YOU_DO = dict(
    you_do_title="Your turn: choose the unit, then read the jug",
    you_do_steps=["First: choose mL or L.",
                  "Next: read each jug.",
                  "Then: write the unit every time."],
    you_do_columns=[
        ("mild", "Mild", ["mL or L? x4", "Read 3 jugs"],
         "Enabling Scaffold - the first line is traced."),
        ("warm", "Warm", ["mL or L? x5", "Read 4 jugs", "1 estimate"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Justify the unit", "Spot the reading error"],
         "Extension - reasoning and error-finding."),
    ],
    you_do_callout="Small = mL.  Large = L.  1 L = 1000 mL.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- First choose millilitres or litres for each item.",
        "- Next read each jug. Trace the water across before you write anything.",
        "- Every answer needs its unit.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you",
        "  and read the first jug together.",
        "- Circulate and check students are tracing, not guessing.",
        "",
        "WATCH FOR:",
        "- Readings with no unit. Ask: 400 what?",
    ],
)


SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Capacity: Litres, Millilitres and the Jug Scale",
    header_notes=[
        "SAY:",
        "- This week is all about capacity - how much a container holds.",
        "- Today we meet the two units, and learn to read a measuring jug.",
        "",
        "TEACHER NOTES:",
        "Week 9 Session 1 of 3. This session covers two source lessons, so keep",
        "the pace up: units and benchmarks first, then reading the jug.",
        "Have three benchmark containers on the front bench all week - a 600 mL",
        "bottle, a 1 L milk carton and a 2 L bottle - plus a teaspoon and a",
        "medicine cup for the small end.",
        "This unit follows Mass, so say the link out loud: a jug scale is the",
        "same scale we read last unit, stood upright.",
    ],
    review_focus="Reading Mass Scales",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Reading a mass scale, back from our last unit.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval, and a deliberate bridge: the same two-job routine",
        "works on the jugs we meet later this lesson.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Which Holds More?",
    launch_materials="A teaspoon, a bucket, and one measuring jug for modelling",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard, and I need two containers.",
        "",
        "DO:",
        "- Have a teaspoon and a bucket at the front, plus a measuring jug for",
        "  the I Do.",
        "- Set up 3 to 4 jug stations if you are running the hands-on rotation.",
    ],
    launch=launch,
    intention="We are learning to choose millilitres or litres and read a "
              "measuring jug.",
    criteria=["I can choose millilitres or litres for an everyday container.",
              "I can estimate a capacity using a benchmark I know.",
              "I can read a jug when the water sits on a labelled line."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone. The second is the",
        "estimating idea the first hinge checks. The third is the jug reading,",
        "which the We Do and the second hinge check.",
    ],
    word_a="Millilitre (mL)",
    word_b="Litre (L)",
    mini_a=mini_millilitre,
    mini_b=mini_litre,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_millilitre,
    vocab_b=vocab_litre,
    explore_title="Choosing the Unit and Reading the Jug",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
        "- Keep the benchmark containers where students can pick them up.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Write the unit every time.",
    exit_questions=("A bucket of water is measured in ____ . A spoon of cough "
                    "syrup is measured in ____ .",
                    "A jug's water sits exactly on the 600 line. What is the "
                    "capacity?"),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. Write the unit on both of them.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: a bucket is litres, a spoon of cough syrup is millilitres.",
        "The jug reads 600 mL.",
        "Sort responses into got it / nearly / needs re-teaching for tomorrow -",
        "Session 2 assumes students can read a jug on a labelled line.",
        "",
        "WATCH FOR:",
        "- Readings with no unit, and students who write 600 L for the jug.",
    ],
    reflect_criteria=["I can choose millilitres or litres for a container.",
                      "I can estimate a capacity using a benchmark I know.",
                      "I can read a jug when the water sits on a labelled line."],
    reflect_question="Turn and talk: name one thing measured in mL and one in L.",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner one thing measured in millilitres and",
        "  one measured in litres.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Tomorrow the water lands BETWEEN the marks, which is the hardest skill",
        "in the unit. Note anyone still shaky on reading a labelled line today.",
    ],
    **YOU_DO
)
