"""Week 8, Session 5 - Converting Grams, Kilograms and Milligrams (Year 3/4).

The Daily Review primes the exact skill the lesson needs: multiplying and
dividing whole numbers by 10, 100 and 1000, shown as digits moving across a
place-value chart rather than as "add a zero". The lesson then applies it to
kg <-> g (core) and g <-> mg (the stretch).

Number Fluency stays on short division with renaming, as in Sessions 1 to 4.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, partition_row,
    pv_columns, step_chip, textbox, vocab_card,
)
import _mass_vis as V
from _mass_common import built, hinge, reteach

SESSION = 5

# Five columns so a single digit still has room to travel three places.
HEADS = ["TTh", "Th", "H", "T", "O"]
CHART_X, CHART_Y, COL_W, ROW_H, HEAD_H = 1.30, 2.15, 1.15, 0.72, 0.52
LABEL_X, LABEL_W = 7.40, 5.30


def _row_y(index):
    return CHART_Y + HEAD_H + index * ROW_H


# ======================================================================================
# Daily Review - multiplying and dividing by 10, 100 and 1000
# ======================================================================================

def _place_value_review(prs, title, prompt, icon_name, rows, first_label, labels,
                        rule, note_lines):
    """One digit travelling across the place-value columns, a row per click."""

    def draw(sl):
        chart = pv_columns(sl, CHART_X, CHART_Y, HEADS, rows, col_w=COL_W,
                           row_h=ROW_H, head_h=HEAD_H, size=28, head_size=18)
        textbox(sl, LABEL_X, _row_y(0) + 0.14, LABEL_W, 0.44, first_label,
                size=20, color=CHALK)
        steps = []
        for index, text in enumerate(labels, start=1):
            ly = _row_y(index) + 0.14
            steps.append(chart["rows"][index] + capture(sl, lambda t=text, y=ly: (
                textbox(sl, LABEL_X, y, LABEL_W, 0.44, t, size=20, bold=True,
                        color=BLACK),
            )))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, CHART_X, 5.90, 11.40, rule, size=20)))
        return steps

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def dr_model(prs):
    return _place_value_review(
        prs, "Daily Review: multiply by 10, 100 and 1000",
        "Watch what happens to the digit 3 each time.", "teacher",
        [["", "", "", "", "3"],
         ["", "", "", "3", "0"],
         ["", "", "3", "0", "0"],
         ["", "3", "0", "0", "0"]],
        "we start with 3",
        ["3 x 10 = 30            1 place left",
         "3 x 100 = 300         2 places left",
         "3 x 1000 = 3000     3 places left"],
        "Multiply: the digits move LEFT. Zeros fill the empty places.",
        [
            "SAY:",
            "- Daily Review. Multiplying by ten, a hundred and a thousand.",
            "- Here is the digit 3, sitting in the ones column.",
            "- Times ten. The 3 moves one place to the left, into the tens. A zero",
            "  holds the ones place. Thirty.",
            "- Times a hundred. Two places left. Three hundred.",
            "- Times a thousand. Three places left. Three thousand.",
            "",
            "DO:",
            "- Trace the 3 with your finger as it moves up the chart.",
            "- Say the place name each time: tens, hundreds, thousands.",
            "",
            "CLICK 1 - times 10, one place left.",
            "CLICK 2 - times 100, two places left.",
            "CLICK 3 - times 1000, three places left.",
            "CLICK 4 - the rule.",
            "",
            "TEACHER NOTES:",
            "Say 'the digits move', not 'add a zero'. Adding a zero breaks the",
            "moment they meet decimals, and it hides what is actually happening.",
            "",
            "WATCH FOR:",
            "- Students who can name the place the digit lands in. That is the",
            "  understanding we want.",
        ])


def dr_turn_a(prs):
    return _place_value_review(
        prs, "Your turn: divide by 10, 100 and 1000",
        "Write all three answers on your whiteboard.", "whiteboard",
        [["", "5", "0", "0", "0"],
         ["", "", "5", "0", "0"],
         ["", "", "", "5", "0"],
         ["", "", "", "", "5"]],
        "we start with 5000",
        ["5000 ÷ 10 = 500        1 place right",
         "5000 ÷ 100 = 50        2 places right",
         "5000 ÷ 1000 = 5        3 places right"],
        "Divide: the digits move RIGHT. The number gets smaller.",
        [
            "SAY:",
            "- Your turn. Five thousand, divided by ten, then a hundred, then a",
            "  thousand.",
            "- Dividing is the other direction. The digits move right.",
            "- Write all three answers on your board before I click.",
            "",
            "DO:",
            "- 90 seconds. Walk the room before you reveal anything.",
            "",
            "CLICK 1 - divided by 10, one place right.",
            "CLICK 2 - divided by 100, two places right.",
            "CLICK 3 - divided by 1000, three places right.",
            "CLICK 4 - the rule.",
            "",
            "WATCH FOR:",
            "- Boards showing 5000, 500, 50 in the wrong order. Ask which one is",
            "  smallest and why.",
            "- Students who say 'take a zero off'. Push for the place-value words.",
        ])


def dr_turn_b(prs):
    rows = [("46 x 100 =", "4600"), ("80 x 10 =", "800"),
            ("7000 ÷ 1000 =", "7"), ("3000 ÷ 100 =", "30")]

    def draw(sl):
        V.sort_box(sl, 7.90, 2.35, 4.20, 3.35, "Remember",
                   ["10   ->   1 place",
                    "100   ->   2 places",
                    "1000   ->   3 places",
                    "",
                    "x  moves them LEFT",
                    "÷  moves them RIGHT"],
                   V.PALE_BLUE, BLUE, size=19)
        steps = []
        for index, (question, answer) in enumerate(rows):
            ry = 2.35 + index * 0.85
            textbox(sl, 1.30, ry, 3.60, 0.68, question, size=26, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda a=answer, y=ry: (
                textbox(sl, 5.10, y, 2.20, 0.68, a, size=26, bold=True,
                        color=GREEN, anchor=MSO_ANCHOR.MIDDLE),
            )))
        return steps

    return built(prs, "Your turn: quick fire", draw=draw, icon_name="whiteboard",
                 note_lines=[
                     "SAY:",
                     "- Four quick ones. Write just the answers, numbered.",
                     "- Count the zeros first. That tells you how many places.",
                     "",
                     "DO:",
                     "- 60 seconds, then reveal one at a time for tick and fix.",
                     "",
                     "CLICK 1 to 4 - the answers, one at a time.",
                     "",
                     "WATCH FOR:",
                     "- 46 x 100 answered as 460. Only one zero was counted.",
                     "- 7000 divided by 1000 answered as 70. Ask how many zeros",
                     "  are in a thousand.",
                 ],
                 prompt="Count the zeros. That is how many places the digits move.")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 752 ÷ 5",
    icon_name="teacher",
    divisor="5",
    digits=["7", "5", "2"],
    quotient=["1", "5", "0"],
    steps=[
        dict(q=(0, "1"),
             text="7 hundreds divided by 5 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="Rename them into the tens column. 20 tens and 5 tens is 25 tens."),
        dict(q=(1, "5"),
             text="25 tens divided by 5 is 5 tens. Nothing is left over."),
        dict(q=(2, "0"), rem=(3, "2"),
             text="2 ones divided by 5 is 0 ones, with 2 ones left over. The 0 holds "
                  "the ones place."),
    ],
    answer="752 ÷ 5 = 150 r 2",
    check="Check: 150 x 5 = 750, and 750 + 2 = 752",
    note_lines=[
        "SAY:",
        "- Our last short division of the week. 752 shared into 5 equal groups.",
        "- H, T and O over the dividend. Start on the left.",
        "- Watch the ones column carefully on this one.",
        "",
        "CLICK 1 - 7 hundreds divided by 5 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so tens holds 25.",
        "CLICK 3 - 25 tens divided by 5 is 5 tens, nothing left.",
        "CLICK 4 - 2 ones divided by 5 is 0 ones, remainder 2.",
        "CLICK 5 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "The place-holding zero is the teaching point. 5 does not go into 2, so we",
        "write 0 in the ones column. Without it the answer reads 15, not 150.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 638 ÷ 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["6", "3", "8"],
    quotient=["1", "5", "9"],
    steps=[
        dict(q=(0, "1"),
             text="6 hundreds divided by 4 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="20 tens and 3 tens is 23 tens."),
        dict(q=(1, "5"),
             text="23 tens divided by 4 is 5 tens. 3 tens are left over."),
        dict(rn=(2, "3"), flag="3 tens become 30 ones",
             text="30 ones and 8 ones is 38 ones."),
        dict(q=(2, "9"), rem=(3, "2"),
             text="38 ones divided by 4 is 9 ones, with 2 ones left over."),
    ],
    answer="638 ÷ 4 = 159 r 2",
    check="Check: 159 x 4 = 636, and 636 + 2 = 638",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 638 shared into 4 equal groups.",
        "- Set out the division bracket and write H, T, O on top.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click.",
        "",
        "CLICK 1 - 6 hundreds divided by 4 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so tens holds 23.",
        "CLICK 3 - 23 tens divided by 4 is 5 tens, 3 tens left.",
        "CLICK 4 - rename 3 tens as 30 ones, so ones holds 38.",
        "CLICK 5 - 38 ones divided by 4 is 9 ones, remainder 2.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards with no small renamed digit. Ask where the leftover went.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="5",
        digits=["7", "5", "2"],
        quotient=["1", "5", "0"],
        renames={1: "2"},
        remainder="2",
        answer="752 ÷ 5 = 150 r 2",
        hints=["7 hundreds divided by 5 is 1 hundred, 2 left over.",
               "Rename 2 hundreds as 20 tens, so tens holds 25.",
               "5 does not go into 2, so write 0 to hold the ones place."],
    ),
    questions=[
        ("505 ÷ 5", "101"),
        ("618 ÷ 6", "103"),
        ("824 ÷ 8", "103"),
        ("947 ÷ 9", "105 r 2"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Every one has a zero in the answer.",
        "- Copy the set-out from the worked example on the left, headers and all.",
        "",
        "DO:",
        "- 6 minutes. Circulate and check nobody has dropped the zero.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Answers of 11, 13 or 15. The place-holding zero has been dropped.",
        "- Questions 2, 3 and 4 also need renaming into the ones column.",
    ],
)



# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        V.packet(sl, 1.90, 2.35, 2.10, 1.90, "Rice", "1 kg", name_size=16,
                 mass_size=20)
        return [
            capture(sl, lambda: (
                textbox(sl, 4.25, 2.95, 0.80, 0.70, "=", size=40, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE),
                textbox(sl, 5.20, 2.85, 4.20, 0.90, "1000 g", size=44, bold=True,
                        color=BLUE, anchor=MSO_ANCHOR.MIDDLE),
            )),
            capture(sl, lambda: V.sort_box(
                sl, 1.90, 4.55, 4.60, 1.30, "So two bags would be",
                ["2 kg  =  2000 g"], V.PALE_BLUE, BLUE, size=22)),
            capture(sl, lambda: V.sort_box(
                sl, 7.20, 4.55, 4.60, 1.30, "And five bags",
                ["5 kg  =  5000 g"], V.PALE_GREEN, GREEN, size=22)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.90, 6.15, 9.90,
                "Kilograms into grams: multiply by 1000.", size=21)),
        ]

    return built(prs, "One kilogram is how many grams?", "whiteboard", draw, [
        "SAY:",
        "- Here is our one kilogram bag again.",
        "- How many grams are inside it? Write the number on your board.",
        "- One thousand. A kilogram is a thousand grams.",
        "- So what about two bags? And five?",
        "- Notice the number gets bigger every time, because grams are the",
        "  smaller unit.",
        "",
        "DO:",
        "- Hold the bag up. Take boards before you click.",
        "- Some of you may remember this from Session 2. If it feels new, that is",
        "  okay - we will build it together.",
        "",
        "CLICK 1 - one kilogram is a thousand grams.",
        "CLICK 2 - two kilograms.",
        "CLICK 3 - five kilograms.",
        "CLICK 4 - today's rule.",
        "",
        "WATCH FOR:",
        "- Answers of 100. That is a hundred, not a thousand - count the zeros",
        "  together.",
    ], prompt="How many grams are in one kilogram? Write it on your whiteboard.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_convert(sl, cx, cy, cw, ch):
    V.object_card(sl, cx - 2.05, cy + 0.55, 1.70, 1.05, "2 kg", label_size=22)
    textbox(sl, cx - 0.25, cy + 0.72, 0.70, 0.70, "->", size=28, bold=True,
            color=ORANGE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    V.object_card(sl, cx + 0.50, cy + 0.55, 1.70, 1.05, "2000 g", label_size=22,
                  fill=V.PALE_GREEN, line=GREEN)
    textbox(sl, cx - 2.10, cy + 1.95, 4.30, 0.34, "same mass, different unit",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_milligram(sl, cx, cy, cw, ch):
    V.paperclip(sl, cx - 1.85, cy + 0.95, 0.90, 0.42)
    textbox(sl, cx - 2.10, cy + 1.45, 1.50, 0.34, "1 g", size=18, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 0.55, cy + 0.92, 1.10, 0.50, "=", size=26, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    V.object_card(sl, cx + 0.60, cy + 0.72, 1.65, 0.90, "1000 mg",
                  label_size=19, fill=V.PALE_GREEN, line=GREEN)
    textbox(sl, cx - 2.10, cy + 1.95, 4.30, 0.34, "a thousand in a single gram",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words for today.",
    "- To convert is to write the same mass using a different unit.",
    "- A milligram is a tiny unit. A thousand of them make one gram.",
    "- Converting never changes the mass. It only changes the unit and the",
    "  number.",
    "",
    "DO:",
    "- Hold up a paperclip and say: about one gram. Now imagine cutting it into",
    "  a thousand pieces.",
    "- Choral response on each word, twice.",
]


def vocab_convert(prs):
    def example(sl, x, y):
        V.object_card(sl, x + 0.30, y + 0.25, 1.70, 1.05, "3 kg", label_size=24)
        textbox(sl, x + 2.10, y + 0.42, 1.10, 0.70, "->", size=28, bold=True,
                color=ORANGE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        V.object_card(sl, x + 3.30, y + 0.25, 1.85, 1.05, "3000 g",
                      label_size=24, fill=V.PALE_GREEN, line=GREEN)
        textbox(sl, x + 0.20, y + 1.42, 4.95, 0.40, "x 1000", size=18, bold=True,
                color=ORANGE, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.76, 4.95, 0.34,
                "Same mass. Bigger number, smaller unit.", size=16, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.object_card(sl, x + 0.30, y + 0.25, 1.70, 1.05, "3 kg", label_size=24)
        textbox(sl, x + 2.10, y + 0.42, 1.10, 0.70, "->", size=28, bold=True,
                color=RED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        V.object_card(sl, x + 3.30, y + 0.25, 1.85, 1.05, "3 g", label_size=24,
                      fill=V.PALE_RED, line=RED)
        textbox(sl, x + 0.20, y + 1.32, 4.95, 0.72,
                "The unit changed but the number did not. That is a thousand "
                "times too light.", size=16, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Convert",
        "To write the same mass using a different unit. The mass stays the same - "
        "only the unit and the number change.",
        ["3 kg and 3000 g are the", "same mass, written two ways."],
        ["Swapping the unit and", "leaving the number alone."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Convert. Say it with me.",
            "- To convert is to write the same mass a different way.",
            "- Three kilograms and three thousand grams are the same amount. The",
            "  bag has not got heavier.",
            "- The number changes because the unit changed. Grams are smaller, so",
            "  you need more of them.",
            "",
            "DO:",
            "- Hold the bag and say both: one kilogram, one thousand grams.",
            "",
            "WATCH FOR:",
            "- Students who change the unit and keep the number. Ask them whether",
            "  the bag got lighter.",
        ])


def vocab_milligram(prs):
    def example(sl, x, y):
        V.object_card(sl, x + 0.25, y + 0.25, 2.20, 1.10, "medicine label",
                      sub="500 mg per tablet", label_size=18)
        textbox(sl, x + 2.65, y + 0.42, 2.50, 0.80,
                "Tiny masses are measured in milligrams.", size=16, color=BLACK)
        textbox(sl, x + 0.20, y + 1.55, 4.95, 0.34, "1 g  =  1000 mg", size=20,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.object_card(sl, x + 0.90, y + 0.30, 3.40, 1.10, "a school bag",
                      sub="4 000 000 mg", label_size=18, fill=V.PALE_RED,
                      line=RED)
        textbox(sl, x + 0.20, y + 1.40, 4.95, 0.72,
                "Millions of milligrams. The unit is far too small to be useful "
                "here - use kilograms.", size=16, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Milligram (mg)",
        "A very small unit of mass. One thousand milligrams make one gram.",
        ["Medicine and vitamins are", "measured in milligrams."],
        ["Heavy things in milligrams", "give silly-huge numbers."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Milligram. Say it with me. The short way to write it is m g.",
            "- Milli means one thousandth. A thousand milligrams make one gram.",
            "- You will see it on medicine boxes and vitamin packets.",
            "- We would never weigh a school bag in milligrams. The number would",
            "  run into the millions.",
            "",
            "DO:",
            "- Show a medicine or vitamin packet if you have one handy.",
            "",
            "TEACHER NOTES:",
            "Milligrams sit beyond the Year 3/4 curriculum - grams and kilograms",
            "are the core. Treat mg as the stretch and keep every student secure",
            "on kg and g first.",
            "",
            "WATCH FOR:",
            "- Students who spot that milli- and kilo- both signal a thousand,",
            "  one smaller and one bigger.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        chart = pv_columns(sl, 6.80, 2.40, HEADS,
                           [["", "", "", "", "4"], ["", "4", "0", "0", "0"]],
                           col_w=1.05, row_h=0.72, head_h=0.52, size=28,
                           head_size=17)
        textbox(sl, 6.80, 2.98, 5.25, 0.44, "", size=12, color=CHALK)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.40, "Step 1"),
                textbox(sl, 2.45, 2.45, 3.90, 0.90,
                        "Grams are smaller, so I need MORE of them. That means "
                        "multiply.", size=19, color=BLACK),
            )),
            chart["rows"][1] + capture(sl, lambda: (
                step_chip(sl, 0.95, 3.55, "Step 2"),
                textbox(sl, 2.45, 3.60, 3.90, 0.90,
                        "1 kg = 1000 g. A thousand has three zeros.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.70, "Step 3"),
                textbox(sl, 2.45, 4.75, 3.90, 0.90,
                        "So the 4 moves three places LEFT. Zeros fill behind it.",
                        size=19, color=BLACK),
            )) + V.place_arrow(sl, 6.80, 4.52, 5.25,
                               "x 1000  =  3 places LEFT", direction="left"),
            capture(sl, lambda: V.answer_banner(
                sl, 6.80, 5.55, 5.25, "4 kg  =  4000 g", size=26)),
        ]

    return built(prs, "Watch me: kilograms into grams", "teacher", draw, [
        "SAY:",
        "- Four kilograms. How many grams is that?",
        "- First I ask myself: am I heading to a smaller unit or a bigger one?",
        "- Grams are smaller, so it takes more of them. The number must get",
        "  bigger, so I multiply.",
        "- One kilogram is a thousand grams. A thousand has three zeros, so the",
        "  digits move three places left.",
        "- The 4 was in the ones. Now it sits in the thousands. Four thousand",
        "  grams.",
        "",
        "DO:",
        "- Point at the place-value chart as the 4 travels.",
        "- Say the place names out loud: ones, tens, hundreds, thousands.",
        "",
        "CLICK 1 - smaller unit means multiply.",
        "CLICK 2 - 1 kg is 1000 g, three zeros.",
        "CLICK 3 - three places left.",
        "CLICK 4 - the answer.",
        "",
        "TEACHER NOTES:",
        "Keep tying it back to the Daily Review. This is the same digit movement,",
        "now with a unit attached.",
    ], prompt="4 kg = ? grams.  Watch how the digits move.")


def i_do_2(prs):
    def draw(sl):
        textbox(sl, 6.80, 2.30, 5.25, 0.60, "2500 g", size=38, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.40, "Step 1"),
                textbox(sl, 2.45, 2.45, 3.90, 0.90,
                        "Kilograms are bigger, so I need FEWER of them. That "
                        "means divide.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.55, "Step 2"),
                textbox(sl, 2.45, 3.60, 3.90, 0.90,
                        "How many whole thousands are inside 2500? Two.", size=19,
                        color=BLACK),
            )) + partition_row(sl, 7.55, 3.15, ["2000", "500"], size=26,
                               box_w=1.60, box_h=0.75, gap=0.55),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.70, "Step 3"),
                textbox(sl, 2.45, 4.75, 3.90, 0.90,
                        "That is 2 kg, with 500 g still left over.", size=19,
                        color=BLACK),
                textbox(sl, 7.55, 4.02, 1.60, 0.40, "= 2 kg", size=19, bold=True,
                        color=GREEN, align=PP_ALIGN.CENTER),
                textbox(sl, 9.70, 4.02, 1.60, 0.40, "= 500 g", size=19, bold=True,
                        color=GREEN, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.80, 4.90, 5.25, "2500 g = 2 kg 500 g",
                                size=24),
                textbox(sl, 6.80, 5.75, 5.25, 0.40,
                        "also written 2.5 kg", size=19, bold=True, color=BLUE,
                        align=PP_ALIGN.CENTER),
            )),
        ]

    return built(prs, "Watch me: grams into kilograms", "teacher", draw, [
        "SAY:",
        "- Now the other direction. Two thousand five hundred grams.",
        "- Kilograms are the bigger unit, so it takes fewer of them. The number",
        "  must get smaller, so I divide.",
        "- How many whole thousands fit inside 2500? Two. That is 2 kilograms.",
        "- What is left? Five hundred grams.",
        "- So 2500 grams is 2 kilograms and 500 grams.",
        "",
        "DO:",
        "- Split the number on the board as you say it: 2000 and 500.",
        "- Mention 2.5 kg but do not dwell on it - the mixed unit is the target",
        "  today.",
        "",
        "CLICK 1 - bigger unit means divide.",
        "CLICK 2 - split off the whole thousands.",
        "CLICK 3 - name the two parts.",
        "CLICK 4 - the answer.",
        "",
        "WATCH FOR:",
        "- Students who answer 25 kg. They have divided by 100, not 1000.",
    ], prompt="2500 g = ? kilograms.  How many whole 1000s are inside?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    OPTIONS = [("A", "30 g", 1.20), ("B", "300 g", 4.85), ("C", "3000 g", 8.50)]

    def draw(sl):
        for label, text, ox in OPTIONS:
            V.option_card(sl, ox, 2.10, 3.00, 0.85, label)
            textbox(sl, ox + 0.70, 2.20, 2.15, 0.65, text, size=24, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        chart = pv_columns(sl, 3.20, 3.10, ["Th", "H", "T", "O"],
                           [["", "", "", "3"], ["3", "0", "0", "0"]],
                           col_w=1.15, row_h=0.72, head_h=0.52, size=28,
                           head_size=18)
        return [
            chart["rows"][1] + capture(sl, lambda: textbox(
                sl, 8.20, 4.10, 4.30, 0.90,
                "x 1000, so the 3 moves three places LEFT.", size=22, bold=True,
                color=RED)),
            capture(sl, lambda: (
                V.answer_banner(sl, 8.50, 2.10, 3.00, "3000 g", size=24, h=0.85),
                icon(sl, "tick", 11.70, 2.12, 0.78),
            )),
        ]

    return hinge(
        prs,
        "How many grams in 3 kilograms?",
        "Hold up A, B or C on your fingers.",
        draw,
        "Adding one zero instead of three",
        "A thousand has three zeros, but students who learned 'times ten, add a "
        "zero' add just one and land on 30, or two and land on 300. The fix is "
        "the place-value chart, not the zero trick: ask how many places the digit "
        "must travel, then count the zeros in 1000 to check. Three zeros, three "
        "places.",
        [
            "SAY:",
            "- Hinge question. Three kilograms is how many grams?",
            "- A is thirty. B is three hundred. C is three thousand.",
            "- Hold up your answer on your fingers so I can see everyone.",
            "",
            "DO:",
            "- 15 seconds thinking time, then fingers up. Scan before you click.",
            "",
            "CLICK 1 - the 3 travelling three places on the chart.",
            "CLICK 2 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose C.",
            "PIVOT if A or B is common - use the optional re-teach slide that",
            "follows, then re-check: how many grams in 6 kilograms?",
        ],
        icon_name="thumb")


def reteach_1(prs):
    def draw(sl):
        V.sort_box(sl, 1.20, 2.30, 5.10, 1.90, "Count the zeros",
                   ["10   has 1 zero   ->   1 place",
                    "100   has 2 zeros   ->   2 places",
                    "1000   has 3 zeros   ->   3 places"],
                   V.PALE_BLUE, BLUE, size=19)
        V.sort_box(sl, 7.00, 2.30, 5.10, 1.90, "So for kilograms to grams",
                   ["5 kg   =   5000 g",
                    "7 kg   =   7000 g",
                    "12 kg   =   12 000 g"],
                   V.PALE_GREEN, GREEN, size=19)
        chart = pv_columns(sl, 3.60, 4.35, ["Th", "H", "T", "O"],
                           [["", "", "", "6"], ["6", "0", "0", "0"]],
                           col_w=1.10, row_h=0.55, head_h=0.44, size=24,
                           head_size=16)
        textbox(sl, 8.30, 4.85, 4.20, 0.80, "6 kg = 6000 g", size=26, bold=True,
                color=GREEN)
        V.rule_banner(sl, 1.20, 6.15, 10.90,
                      "Three zeros in 1000, so three places. Every time.",
                      size=21)
        return chart

    return reteach(prs, "Count the zeros in 1000",
                   "The number of zeros tells you how many places to move.",
                   draw, [
                       "SAY:",
                       "- Let us slow this down. Look at the zeros.",
                       "- Ten has one zero, so one place. A hundred has two, so",
                       "  two places. A thousand has three, so three places.",
                       "- One kilogram is a thousand grams. Three zeros. Three",
                       "  places.",
                       "- Six kilograms. The 6 travels three places and lands in",
                       "  the thousands. Six thousand grams.",
                       "",
                       "DO:",
                       "- Count the zeros in 1000 out loud together.",
                       "- Re-check with 6 kilograms before you move on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        ladder = V.unit_step(sl, 1.60, 2.75, 10.20, "milligram (mg)", "gram (g)",
                             "x 1000")
        chart = pv_columns(sl, 3.20, 4.05, ["Th", "H", "T", "O"],
                           [["", "", "", "3"], ["3", "0", "0", "0"]],
                           col_w=1.10, row_h=0.62, head_h=0.46, size=24,
                           head_size=16)
        return [
            ladder["lower"] + ladder["upper"] + ladder["down"],
            chart["rows"][1] + capture(sl, lambda: textbox(
                sl, 8.10, 4.75, 4.30, 0.80,
                "3 x 1000, so three places LEFT.", size=21, bold=True,
                color=RED)),
            ladder["up"] + capture(sl, lambda: V.answer_banner(
                sl, 2.60, 6.05, 8.10, "3 g  =  3000 mg", size=26)),
        ]

    return built(prs, "Together: grams into milligrams", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. A new unit: the milligram.",
        "- One gram is a thousand milligrams. Same jump as before.",
        "- So three grams is how many milligrams? Work it out with your partner.",
        "- Three, moving three places left. Three thousand milligrams.",
        "- And going back the other way is a divide by a thousand.",
        "",
        "DO:",
        "- 90 seconds with a partner, then cold call two pairs.",
        "- Ask them which direction they moved, and how they knew.",
        "",
        "CLICK 1 - one gram is a thousand milligrams.",
        "CLICK 2 - the 3 travelling three places.",
        "CLICK 3 - the answer, and the way back.",
        "",
        "WATCH FOR:",
        "- Pairs who spot that g to mg is the same move as kg to g. That is the",
        "  generalisation.",
    ], prompt="With your partner: how many milligrams in 3 grams?",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        V.option_card(sl, 1.60, 2.10, 4.20, 0.90, "A")
        textbox(sl, 2.35, 2.20, 3.30, 0.70, "2500 mg", size=24, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        V.option_card(sl, 7.10, 2.10, 4.20, 0.90, "B")
        textbox(sl, 7.85, 2.20, 3.30, 0.70, "3 g", size=24, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        return [
            capture(sl, lambda: (
                textbox(sl, 1.60, 3.25, 9.70, 0.44,
                        "They are not in the same unit yet. 1 g = 1000 mg.",
                        size=22, bold=True, color=RED),
                V.object_card(sl, 7.10, 3.85, 4.20, 0.85, "3 g  =  3000 mg",
                              label_size=22, fill=V.PALE_GREEN, line=GREEN),
            )),
            capture(sl, lambda: (
                V.object_card(sl, 1.60, 3.85, 4.20, 0.85, "2500 mg",
                              label_size=22),
                textbox(sl, 1.60, 4.90, 9.70, 0.44,
                        "3000 mg is more than 2500 mg.", size=22, bold=True,
                        color=BLACK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 7.10, 2.10, 4.20, "3 g", size=24, h=0.90),
                icon(sl, "tick", 11.55, 2.10, 0.80),
            )),
        ]

    return hinge(
        prs,
        "Which one is heavier?",
        "2500 mg or 3 g? Thumbs UP for A, thumbs DOWN for B.",
        draw,
        "Comparing the bare numbers and ignoring the units",
        "Read as plain numbers, 2500 looks enormous beside 3, so A wins easily. "
        "But the units are different sizes, so the numbers cannot be compared "
        "yet. Convert first: 3 g is 3000 mg, which beats 2500 mg. The rule is the "
        "same one from the capacity and length work - same unit before you "
        "compare.",
        [
            "SAY:",
            "- Hinge question. Which is heavier: two thousand five hundred",
            "  milligrams, or three grams?",
            "- Careful. Look at the units before you decide.",
            "- Thumbs up for A, thumbs down for B.",
            "",
            "DO:",
            "- 20 seconds thinking time, then thumbs. Scan before you click.",
            "",
            "CLICK 1 - convert 3 g into milligrams.",
            "CLICK 2 - now the two numbers can be compared.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose B.",
            "PIVOT if A is common - use the optional re-teach slide that follows,",
            "then re-check: which is heavier, 1500 g or 2 kg?",
        ],
        icon_name="thumb")


def reteach_2(prs):
    def draw(sl):
        V.sort_box(sl, 1.20, 2.30, 5.10, 2.05, "Step 1: same unit",
                   ["2 kg  =  2000 g", "", "now both are in grams"],
                   V.PALE_BLUE, BLUE, size=20)
        V.sort_box(sl, 7.00, 2.30, 5.10, 2.05, "Step 2: now compare",
                   ["2000 g  >  1500 g", "", "so 2 kg is heavier"],
                   V.PALE_GREEN, GREEN, size=20)
        V.order_row(sl, 2.40, 4.75, 8.50,
                    [("1500 g", None), ("2 kg", None)], h=0.80, size=22)
        V.rule_banner(sl, 1.20, 6.05, 10.90,
                      "Convert first. Then compare. Never compare across units.",
                      size=21)

    return reteach(prs, "Same unit before you compare",
                   "Which is heavier: 1500 g or 2 kg?",
                   draw, [
                       "SAY:",
                       "- You cannot compare a gram number with a kilogram number",
                       "  straight away. They are different sizes.",
                       "- So change one of them first. Two kilograms is two",
                       "  thousand grams.",
                       "- Now both are in grams, and two thousand beats one",
                       "  thousand five hundred.",
                       "- Two kilograms is heavier.",
                       "",
                       "DO:",
                       "- Write the conversion on the board before the comparison,",
                       "  every time.",
                       "- Re-check with 2500 mg against 3 g before you move on.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "4 kg = ? grams", size=19, bold=True,
            color=BLACK)
    chart = pv_columns(sl, x + 0.35, y + 0.45, HEADS,
                       [["", "", "", "", "4"], ["", "4", "0", "0", "0"]],
                       col_w=0.85, row_h=0.60, head_h=0.44, size=22, head_size=14)
    V.place_arrow(sl, x + 0.35, y + 2.25, 4.25, "x 1000  =  3 places LEFT",
                  direction="left", h=0.32)
    V.answer_banner(sl, x + 0.60, y + 3.10, 3.75, "4 kg  =  4000 g", size=20,
                    h=0.55)
    return chart


YOU_DO = dict(
    you_do_title="Your turn: convert, then compare",
    you_do_steps=["First: decide multiply or divide.",
                  "Next: count the zeros.",
                  "Then: move the digits."],
    you_do_columns=[
        ("mild", "Mild", ["kg to g x4", "g to kg x2"],
         "Enabling Scaffold - the chart is drawn for you."),
        ("warm", "Warm", ["Convert x6", "Mixed units x2", "Compare 2"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Grams and milligrams", "Order mixed units"],
         "Extension - three units and reasoning."),
    ],
    you_do_callout="1 kg = 1000 g.    1 g = 1000 mg.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Before every question ask yourself: bigger unit or smaller unit?",
        "- Smaller unit means multiply. Bigger unit means divide.",
        "- Then count the zeros and move the digits that many places.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you",
        "  and do the first conversion together on the chart.",
        "- Circulate and check the direction is decided before any calculating.",
        "",
        "WATCH FOR:",
        "- Answers a thousand times out. The direction was chosen wrongly.",
        "- Students still adding a single zero. Send them back to count the",
        "  zeros in 1000.",
    ],
)


SESSION_5 = dict(
    session=5,
    lesson_label="Lesson 5",
    topic="Mass: Converting Grams, Kilograms and Milligrams",
    header_notes=[
        "SAY:",
        "- This is our last mass lesson. Today we change one unit into another.",
        "- Kilograms into grams, grams into kilograms, and grams into milligrams.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 5 of 5. The Daily Review deliberately primes the lesson:",
        "multiplying and dividing by 10, 100 and 1000 is the same digit movement",
        "the conversions rely on.",
        "Grams and kilograms are the Year 3/4 core. Milligrams are a stretch that",
        "sits above the year level - keep every student secure on kg and g first.",
        "Have ready: the 1 kg benchmark bag, a paperclip, and a medicine or",
        "vitamin packet showing a milligram dose if you have one.",
    ],
    review_focus="Multiplying and Dividing by 10, 100 and 1000",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Multiplying and dividing by ten, a hundred and a",
        "  thousand.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "This primes today's lesson directly. Insist on place-value language -",
        "'the digits move' - rather than 'add a zero'.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Grams in a Kilogram",
    launch_materials="The 1 kg benchmark bag and a paperclip",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard, and I need the benchmark bag.",
        "",
        "DO:",
        "- Have the 1 kg bag and a paperclip ready on the front bench.",
        "- Print the practice sheet, scaffold and extension before the lesson.",
    ],
    launch=launch,
    intention="We are learning to convert between grams, kilograms and milligrams.",
    criteria=["I can say how many grams are in one kilogram.",
              "I can change kilograms into grams and grams into kilograms.",
              "I can explain why multiplying by 1000 moves the digits 3 places."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is one fact and is reachable for everyone. The second",
        "is today's core work. The third asks for the place-value explanation and",
        "is the stretch.",
    ],
    word_a="Convert",
    word_b="Milligram (mg)",
    mini_a=mini_convert,
    mini_b=mini_milligram,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_convert,
    vocab_b=vocab_milligram,
    explore_title="Converting Between Mass Units",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
        "- Keep the benchmark bag and a blank place-value chart on the support",
        "  table.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Show how you know.",
    exit_questions=("Change 6 kg into grams.",
                    "Change 4500 g into kilograms and grams."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task of the unit, on your whiteboard.",
        "- Two conversions. Show me how you know, not just the answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 6 kg = 6000 g. 4500 g = 4 kg 500 g.",
        "Look for the direction being named - smaller unit so multiply, bigger",
        "unit so divide - and for three places, not one.",
        "Use this to judge who is ready for decimals next term.",
        "",
        "WATCH FOR:",
        "- 60 g or 600 g for the first one. Only one or two zeros were counted.",
        "- 45 kg for the second. Divided by 100 instead of 1000.",
    ],
    reflect_criteria=["I can say how many grams are in one kilogram.",
                      "I can change kilograms into grams and grams into kilograms.",
                      "I can explain why multiplying by 1000 moves the digits "
                      "3 places."],
    reflect_question="Turn and talk: how do you decide whether to multiply or "
                     "divide when you change units?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now think back over the whole week, not just today.",
        "- Turn and tell your partner how you decide whether to multiply or",
        "  divide when you change units.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take three or four partner answers to finish the unit.",
        "",
        "TEACHER NOTES:",
        "End-of-unit reflection. Listen for 'smaller unit so more of them, so",
        "multiply'. Note anyone still moving one place instead of three for",
        "follow-up next week.",
    ],
    **YOU_DO
)
