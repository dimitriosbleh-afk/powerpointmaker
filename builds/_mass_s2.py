"""Week 8, Session 2 - Grams and Kilograms (Year 3/4)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, clock_face, digital_box,
    icon, step_chip, textbox, vocab_card,
)
import _mass_vis as V
from _mass_common import built, clock_review, hinge, reteach

SESSION = 2


# ======================================================================================
# Daily Review - analogue and digital time
# ======================================================================================

def dr_model(prs):
    return clock_review(
        prs, "Daily Review: write the digital time", 7, 15,
        "Short hand for the hour, then count the minutes in fives.", "teacher",
        [
            "SAY:",
            "- Daily Review. Matching an analogue clock to a digital time.",
            "- Watch me. Short hand first: it is just past 7, so the hour is 7.",
            "- Long hand on the 3. Count in fives: 5, 10, 15.",
            "- Seven fifteen. We write it 7 colon 1 5.",
            "",
            "DO:",
            "- Point to the short hand, then count the fives around the outside.",
            "",
            "CLICK 1 - the hour.",
            "CLICK 2 - the minute numbers.",
            "CLICK 3 - the minutes counted in fives.",
            "CLICK 4 - the digital time.",
            "",
            "TEACHER NOTES:",
            "Digital time always shows two digits of minutes, so quarter past is 15,",
            "not 3.",
        ],
        "The short hand is just past 7, so the hour is 7.",
        "The long hand is on 3, and 3 fives is 15 minutes.")


def dr_turn_a(prs):
    return clock_review(
        prs, "Your turn: write the digital time", 2, 50,
        "Write the digital time on your whiteboard.", "whiteboard",
        [
            "SAY:",
            "- Your turn on your whiteboard. Write this as a digital time.",
            "- Careful with this one. Look at the short hand before you decide.",
            "",
            "DO:",
            "- 45 seconds, then chin it. Scan the room before you click.",
            "",
            "CLICK 1 - the hour.",
            "CLICK 2 - the minute numbers.",
            "CLICK 3 - the minutes counted in fives.",
            "CLICK 4 - the digital time.",
            "",
            "WATCH FOR:",
            "- Boards showing 2:10. The long hand is near the 10, but counting in",
            "  fives gives 50 minutes, not 10.",
        ],
        "The short hand is nearly at 3, but it has not got there, so the hour is 2.",
        "The long hand is on 10, and 10 fives is 50 minutes.")


def dr_turn_b(prs):
    cx, cy, r = 10.35, 4.15, 1.60

    def draw(sl):
        digital_box(sl, 1.30, 3.60, 3.20, 1.10, "11:05", size=48)
        textbox(sl, 1.30, 4.85, 3.20, 0.34, "the digital time", size=16, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        parts = clock_face(sl, cx, cy, r, 11, 5)
        return [
            capture(sl, lambda: textbox(
                sl, 5.00, 2.30, 3.30, 0.90,
                "The hour is 11, so the short hand sits just past the 11.",
                size=19, color=BLACK)),
            capture(sl, lambda: textbox(
                sl, 5.00, 3.45, 3.30, 0.90,
                "5 minutes is one lot of five, so the long hand is on the 1.",
                size=19, color=BLACK)),
            parts["face"] + parts["numbers"],
            parts["hands"] + capture(sl, lambda: V.answer_banner(
                sl, 4.90, 5.90, 3.50, "11:05", size=28)),
        ]

    return built(prs, "Your turn: where do the hands point?", "whiteboard", draw, [
        "SAY:",
        "- One more, but the other way round. The digital clock says 11:05.",
        "- Where would the two hands point on an analogue clock?",
        "- Draw the clock on your whiteboard and put both hands on it.",
        "",
        "DO:",
        "- 60 seconds. Walk the room and look for the short hand near 11.",
        "",
        "CLICK 1 - where the short hand goes.",
        "CLICK 2 - where the long hand goes.",
        "CLICK 3 - the clock face.",
        "CLICK 4 - the hands, and the time.",
        "",
        "WATCH FOR:",
        "- Students who put the long hand on the 5. Five minutes is one jump of",
        "  five, so the long hand lands on the 1.",
    ], prompt="Draw the clock on your whiteboard and put both hands on it.")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 943 ÷ 7",
    icon_name="teacher",
    divisor="7",
    digits=["9", "4", "3"],
    quotient=["1", "3", "4"],
    steps=[
        dict(q=(0, "1"),
             text="9 hundreds divided by 7 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="Rename them into the tens column. 20 tens and 4 tens is 24 tens."),
        dict(q=(1, "3"),
             text="24 tens divided by 7 is 3 tens. 3 tens are left over."),
        dict(rn=(2, "3"), flag="3 tens become 30 ones",
             text="Rename them into the ones column. 30 ones and 3 ones is 33 ones."),
        dict(q=(2, "4"), rem=(3, "5"),
             text="33 ones divided by 7 is 4 ones, with 5 ones left over."),
    ],
    answer="943 ÷ 7 = 134 r 5",
    check="Check: 134 x 7 = 938, and 938 + 5 = 943",
    note_lines=[
        "SAY:",
        "- Watch me. 943 shared into 7 equal groups.",
        "- Same routine as yesterday. H, T and O over the dividend, start on the left.",
        "- Whatever is left over gets RENAMED into the next column.",
        "",
        "CLICK 1 - 9 hundreds divided by 7 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so tens holds 24.",
        "CLICK 3 - 24 tens divided by 7 is 3 tens, 3 tens left.",
        "CLICK 4 - rename 3 tens as 30 ones, so ones holds 33.",
        "CLICK 5 - 33 ones divided by 7 is 4 ones, remainder 5.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. 1 hundred becomes 10 tens; 1 ten becomes 10 ones.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 562 ÷ 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["5", "6", "2"],
    quotient=["1", "4", "0"],
    steps=[
        dict(q=(0, "1"),
             text="5 hundreds divided by 4 is 1 hundred. 1 hundred is left over."),
        dict(rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="10 tens and 6 tens is 16 tens."),
        dict(q=(1, "4"), text="16 tens divided by 4 is 4 tens. Nothing left over."),
        dict(q=(2, "0"), rem=(3, "2"),
             text="2 ones divided by 4 is 0 ones, with 2 ones left over. The 0 holds "
                  "the ones place."),
    ],
    answer="562 ÷ 4 = 140 r 2",
    check="Check: 140 x 4 = 560, and 560 + 2 = 562",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 562 shared into 4 equal groups.",
        "- Watch the last column carefully on this one.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click.",
        "",
        "CLICK 1 - 5 hundreds divided by 4 is 1 hundred, 1 hundred left.",
        "CLICK 2 - rename 1 hundred as 10 tens, so tens holds 16.",
        "CLICK 3 - 16 tens divided by 4 is 4 tens, nothing left.",
        "CLICK 4 - 2 ones divided by 4 is 0 ones, remainder 2.",
        "CLICK 5 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "The zero is the teaching point. 4 does not go into 2, so we write 0 in the",
        "ones column to hold the place. Without it the answer reads 14, not 140.",
        "",
        "WATCH FOR:",
        "- Boards showing 14 r 2. The place-holding zero has been dropped.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="7",
        digits=["9", "4", "3"],
        quotient=["1", "3", "4"],
        renames={1: "2", 2: "3"},
        remainder="5",
        answer="943 ÷ 7 = 134 r 5",
        hints=["9 hundreds divided by 7 is 1 hundred, 2 left over.",
               "Rename 2 hundreds as 20 tens, so tens holds 24.",
               "Rename 3 tens as 30 ones, so ones holds 33."],
    ),
    questions=[
        ("693 ÷ 3", "231"),
        ("584 ÷ 4", "146"),
        ("936 ÷ 6", "156"),
        ("719 ÷ 4", "179 r 3"),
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

PACKETS = [("Sugar", "1 kg"), ("Plain Flour", "1 kg"), ("Potato Chips", "175 g"),
           ("Vegemite", "220 g")]


def launch(prs):
    def draw(sl):
        steps = []
        for index, (name, mass) in enumerate(PACKETS):
            steps.append(capture(sl, lambda i=index, n=name, m=mass: V.packet(
                sl, 1.95 + i * 2.55, 2.55, 2.05, 2.05, n, m)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 2.60, 5.15, 8.10,
            "Heavy things use kg. Light things use g.", size=21)))
        return steps

    return built(prs, "Find the unit: grams or kilograms?", "whiteboard", draw, [
        "SAY:",
        "- Here are some things from the supermarket.",
        "- Find the unit printed on each packet. Is it grams or kilograms?",
        "- Write g or kg for each one on your whiteboard.",
        "",
        "DO:",
        "- Hold up the real packets as each one appears. Take answers for each.",
        "",
        "CLICK 1 to 4 - the four packets, one at a time.",
        "CLICK 5 - the pattern students have just noticed.",
        "",
        "WATCH FOR:",
        "- Students who spot that heavy items use kg and light items use g. That is",
        "  exactly the rule we teach next.",
    ], prompt="Read each packet. Write g or kg on your whiteboard.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_gram(sl, cx, cy, cw, ch):
    textbox(sl, cx - 2.00, cy + 0.44, 1.30, 1.00, "g", size=60, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    V.paperclip(sl, cx - 0.35, cy + 0.36, 0.78, 0.38)
    textbox(sl, cx - 0.62, cy + 0.82, 1.35, 0.30, "1 g", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.object_card(sl, cx + 0.55, cy + 0.34, 1.55, 1.10, "apple", sub="about 150 g",
                  label_size=17)
    textbox(sl, cx - 2.00, cy + 1.86, 4.00, 0.34, "the unit for light things",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_kilogram(sl, cx, cy, cw, ch):
    textbox(sl, cx - 2.00, cy + 0.44, 1.30, 1.00, "kg", size=60, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    V.packet(sl, cx - 0.45, cy + 0.28, 1.35, 1.50, "Sugar", "1 kg", name_size=13,
             mass_size=15)
    V.object_card(sl, cx + 1.05, cy + 0.34, 1.05, 1.10, "melon", sub="5 kg",
                  label_size=16)
    textbox(sl, cx - 2.00, cy + 1.86, 4.00, 0.34, "the unit for heavy things",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two units of mass today. Gram, and we write it g.",
    "- Kilogram, and we write it k g.",
    "- Say them with me. A gram is tiny - about one paperclip.",
    "- A kilogram is much bigger - about a bag of sugar.",
    "",
    "DO:",
    "- Hold up a paperclip for gram, then the 1 kg bag for kilogram.",
    "- Choral response on each word, twice.",
]


def vocab_gram(prs):
    def example(sl, x, y):
        V.paperclip(sl, x + 0.35, y + 0.18, 0.90, 0.42)
        textbox(sl, x + 1.45, y + 0.20, 3.50, 0.40, "1 paperclip is about 1 g",
                size=17, bold=True, color=GREEN)
        V.packet(sl, x + 0.35, y + 0.70, 1.55, 1.45, "Chips", "175 g",
                 name_size=13, mass_size=16)
        V.packet(sl, x + 2.20, y + 0.70, 1.55, 1.45, "Vegemite", "220 g",
                 name_size=13, mass_size=16)

    def nonexample(sl, x, y):
        V.packet(sl, x + 0.35, y + 0.30, 1.75, 1.65, "Watermelon", "5000 g",
                 name_size=13, mass_size=15)
        textbox(sl, x + 2.35, y + 0.55, 2.60, 1.20,
                "5000 grams is correct, but it is a clumsy number. 5 kg is easier "
                "to say and picture.", size=16, color=RED)

    return vocab_card(
        prs, "Gram (g)",
        "The small unit of mass. We use grams for light things.",
        ["An apple is about 150 g.", "A paperclip is about 1 g."],
        ["A watermelon in grams", "gives a silly-huge number."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Gram. Say it with me. We write it with a small g.",
            "- A gram is a small unit, so we use it for light things.",
            "- One paperclip is about one gram. An apple is about 150 grams.",
            "- You could write a watermelon in grams, but 5000 g is a clumsy number.",
            "",
            "DO:",
            "- Pass a paperclip around so students feel how light one gram is.",
            "",
            "WATCH FOR:",
            "- Students who think grams are always more accurate, so always better.",
        ])


def vocab_kilogram(prs):
    def example(sl, x, y):
        V.packet(sl, x + 0.35, y + 0.20, 1.60, 1.75, "Sugar", "1 kg",
                 name_size=14, mass_size=18)
        V.object_card(sl, x + 2.25, y + 0.20, 2.70, 0.80, "watermelon ~ 5 kg",
                      label_size=16)
        V.object_card(sl, x + 2.25, y + 1.15, 2.70, 0.80, "school bag ~ 4 kg",
                      label_size=16)

    def nonexample(sl, x, y):
        V.object_card(sl, x + 0.35, y + 0.20, 2.30, 0.80, "strawberry", sub=None,
                      label_size=17)
        textbox(sl, x + 2.85, y + 0.28, 2.10, 0.60, "0.02 kg?", size=24, bold=True,
                color=RED)
        textbox(sl, x + 0.35, y + 1.20, 4.60, 0.75,
                "A strawberry in kilograms gives a tiny, awkward number. Use grams: "
                "about 20 g.", size=16, color=RED)

    return vocab_card(
        prs, "Kilogram (kg)",
        "The bigger unit of mass. 1 kilogram is the same as 1000 grams.",
        ["A bag of sugar is 1 kg.", "A watermelon is about 5 kg."],
        ["A strawberry in kilograms", "gives a tiny, awkward number."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Kilogram. Say it with me. We write it k g, two letters.",
            "- One kilogram is 1000 grams. Say that with me too.",
            "- We use kilograms for heavy things: a bag of sugar, a school bag.",
            "- We would not use kilograms for a strawberry - the number gets tiny.",
            "",
            "DO:",
            "- Pass the 1 kg bag around so every student feels a kilogram.",
            "",
            "WATCH FOR:",
            "- Students who reach for kg by default. Ask: would the number be silly?",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 3.90, 0.80,
                        "Ask: is this a light thing or a heavy thing?", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.15, "Step 2"),
                textbox(sl, 2.45, 3.22, 3.90, 0.80,
                        "Light things go in grams. An apple is about 150 g.",
                        size=19, color=BLACK),
                V.sort_box(sl, 6.60, 2.15, 2.85, 1.95, "grams (g)",
                           ["apple  150 g", "strawberry  20 g", "pencil  10 g"],
                           V.PALE_BLUE, BLUE),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.10, "Step 3"),
                textbox(sl, 2.45, 4.17, 3.90, 0.80,
                        "Heavy things go in kilograms. A watermelon is about 5 kg.",
                        size=19, color=BLACK),
                V.sort_box(sl, 9.65, 2.15, 2.85, 1.95, "kilograms (kg)",
                           ["watermelon  5 kg", "school bag  4 kg", "dog  20 kg"],
                           V.PALE_GREEN, GREEN),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.05, 5.40,
                                "Light -> g.   Heavy -> kg.", size=26),
                V.rule_banner(sl, 6.60, 5.05, 5.90,
                              "1000 g  =  1 kg", size=24, h=0.72),
            )),
        ]

    return built(prs, "Watch me: grams for light, kilograms for heavy", "teacher",
                 draw, [
                     "SAY:",
                     "- Grams measure light things. An apple is about 150 grams.",
                     "- Kilograms measure heavy things. A watermelon is about 5",
                     "  kilograms.",
                     "- One thousand grams makes one kilogram.",
                     "- My rule of thumb: would the number be silly-huge in grams?",
                     "  Then use kilograms.",
                     "",
                     "DO:",
                     "- Hold up an apple-sized object, then the heavy bag.",
                     "",
                     "CLICK 1 - the question to ask yourself.",
                     "CLICK 2 - the grams box.",
                     "CLICK 3 - the kilograms box.",
                     "CLICK 4 - the rule, and the conversion.",
                     "",
                     "MISCONCEPTION:",
                     "Some students think the smaller unit is always more accurate,",
                     "so always better. Writing a watermelon as 5000 g is correct but",
                     "clumsy. The best unit gives a number you can picture.",
                 ], prompt="Which unit fits: the small one, or the big one?")


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 3.90, 0.80,
                        "A benchmark is a mass I already know.", size=19,
                        color=BLACK),
                V.benchmark_tile(sl, 6.90, 2.15, 2.30, 1.60, "Benchmark", "1 kg",
                                 "bag of sugar"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.15, "Step 2"),
                textbox(sl, 2.45, 3.22, 3.90, 0.80,
                        "The dial agrees: the bag reads 1 kg.", size=19,
                        color=BLACK),
                V.dial(sl, 11.05, 3.60, 1.45, 0, 3, 1, value=1, unit="kg", minor=2,
                       label_size=15),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.10, "Step 3"),
                textbox(sl, 2.45, 4.17, 3.90, 0.80,
                        "A pineapple feels like the sugar, so about 1 to 2 kg.",
                        size=19, color=BLACK),
                V.object_card(sl, 6.90, 3.95, 2.30, 0.80, "pineapple",
                              label_size=17),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.05, 5.40,
                                "Pineapple: about 1 to 2 kg", size=24),
                V.rule_banner(sl, 0.95, 5.92, 5.40,
                              "Estimate by comparing, not guessing.", size=19),
            )),
        ]

    return built(prs, "Watch me: use a benchmark to estimate", "teacher", draw, [
        "SAY:",
        "- A benchmark is something whose mass I already know.",
        "- I know this bag of sugar is one kilogram. The dial agrees - it reads 1 kg.",
        "- A block of butter is another one: about 500 grams, half a kilogram.",
        "- Now I hold the pineapple. It feels close to the sugar bag.",
        "- So I estimate about 1 to 2 kilograms. I reasoned from a mass I know.",
        "",
        "DO:",
        "- Pass the 1 kg bag around before you click. Let students feel a kilogram.",
        "",
        "CLICK 1 - the benchmark.",
        "CLICK 2 - the dial reading 1 kg.",
        "CLICK 3 - comparing a new object to it.",
        "CLICK 4 - the estimate and the rule.",
        "",
        "TEACHER NOTES:",
        "The feel of a kilogram is the goal here. Benchmarks let students estimate",
        "without a scale.",
    ], prompt="What do I compare a new object to when I have no scale?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        V.object_card(sl, 1.10, 2.15, 3.10, 1.10, "a strawberry",
                      sub="lifts with one finger", label_size=19)
        return [
            capture(sl, lambda: V.sort_boxes(
                sl, 4.70, 2.10, 7.25, 1.65,
                "grams (g)", ["light - lifts with one finger"],
                "kilograms (kg)", ["heavy - needs two hands"], gap=0.40)),
            capture(sl, lambda: (
                V.clips_row(sl, 1.30, 3.60, 20, w=0.24, h=0.22, per_row=10,
                            gap=0.06),
                textbox(sl, 1.10, 4.22, 3.40, 0.34, "about 20 paperclips", size=15,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 4.70, 4.15, 5.90, "Grams - about 20 g", size=28),
                icon(sl, "tick", 10.85, 4.12, 0.72),
            )),
        ]

    return hinge(
        prs,
        "Grams or kilograms for a strawberry?",
        "Write g or kg, and one word to say why.",
        draw,
        "Reaching for kilograms by default",
        "Kilogram is the unit students hear most, so it becomes the automatic "
        "answer whether the object is heavy or not. A strawberry in kilograms is "
        "0.02 kg - a number nobody can picture. Send them back to the sort: if you "
        "can lift it with one finger, it belongs in grams.",
        [
            "SAY:",
            "- Whiteboards up. Would you measure a strawberry in grams or kilograms?",
            "- Write g or kg, and one word to say why.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - the two sorting boxes.",
            "CLICK 2 - a strawberry is about 20 paperclips.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write g. Move to the We Do.",
            "PIVOT if the room writes kg - use the optional re-teach slide that",
            "follows, then re-check with a school bag full of books.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.sort_boxes(sl, 1.40, 2.20, 10.50, 2.55,
                     "One finger  ->  grams (g)",
                     ["strawberry", "pencil", "slice of bread", "an apple"],
                     "Two hands  ->  kilograms (kg)",
                     ["school bag of books", "watermelon", "bag of sugar", "a dog"],
                     gap=0.60)
        V.rule_banner(sl, 2.40, 5.05, 8.50,
                      "Can you lift it with one finger? Then it is grams.", size=20)
        textbox(sl, 0.95, 5.90, 11.40, 0.45,
                "Re-check together: a school bag full of books - grams or kilograms?",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "One finger or two hands",
                   "Forget the numbers. Just pick up the object in your head.",
                   draw, [
                       "SAY:",
                       "- Another way in. Do not think about numbers at all.",
                       "- Picture picking the object up.",
                       "- Can you lift it with one finger? Then it goes in grams.",
                       "- Do you need two hands, or is it a real effort? Kilograms.",
                       "",
                       "DO:",
                       "- Mime lifting a light object, then a heavy one.",
                       "- Re-check with the school bag before you move on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.benchmark_tile(sl, 1.10, 2.20, 2.60, 1.85, "Benchmark", "1 kg",
                         "1 L of water")
        V.object_card(sl, 4.20, 2.20, 2.60, 1.85, "pineapple", sub="how heavy?",
                      label_size=19)
        return [
            capture(sl, lambda: (
                step_chip(sl, 7.30, 2.20, "Step 1"),
                textbox(sl, 8.80, 2.27, 3.70, 0.80,
                        "Hold both. Which one is heavier?", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 7.30, 3.25, "Step 2"),
                textbox(sl, 8.80, 3.32, 3.70, 0.80,
                        "A bit heavier, so it is more than 1 kg.", size=19,
                        color=BLACK),
                V.compare_line(sl, 1.10, 5.05, 5.70,
                               [(0.42, "1 kg benchmark", GREEN),
                                (0.80, "pineapple", ORANGE)]),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 7.30, 4.45, 5.20,
                                "About 1 to 2 kg", size=28),
                V.rule_banner(sl, 7.30, 5.38, 5.20,
                              "Name the benchmark in your reason.", size=19),
            )),
        ]

    return built(prs, "Together: estimate with a benchmark", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. A one litre water bottle is about one kilogram.",
        "- That is our benchmark.",
        "- Estimate the mass of a pineapple. Heavier or lighter than the bottle?",
        "- About how many kilograms? Write your estimate AND your reason.",
        "",
        "DO:",
        "- Hold the water bottle up. 90 seconds with a partner, then cold call two",
        "  pairs.",
        "- Accept any sensible range. The reasoning is what you are marking.",
        "",
        "CLICK 1 - compare it to the benchmark.",
        "CLICK 2 - heavier, so more than 1 kg.",
        "CLICK 3 - the estimate and the rule.",
        "",
        "WATCH FOR:",
        "- Pairs who name the bottle in their reason. That is benchmark reasoning.",
        "- Pairs who guess a number with no comparison. Hand them the bottle.",
    ], prompt="With your partner: heavier or lighter than the water? About how many kg?",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        V.option_card(sl, 1.30, 2.15, 4.60, 1.10, "A")
        textbox(sl, 2.05, 2.35, 3.70, 0.70, "Jordan says 700 grams", size=22,
                bold=True, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        V.option_card(sl, 6.90, 2.15, 4.60, 1.10, "B")
        textbox(sl, 7.65, 2.35, 3.70, 0.70, "Alex says 700 kilograms", size=22,
                bold=True, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        return [
            capture(sl, lambda: (
                V.packet(sl, 1.90, 3.45, 1.40, 1.55, "Sugar", "1 kg",
                         name_size=13, mass_size=15),
                textbox(sl, 3.50, 3.60, 2.30, 1.20,
                        "700 kg would be 700 bags of sugar - a whole trailer.",
                        size=16, bold=True, color=RED),
            )),
            capture(sl, lambda: (
                V.object_card(sl, 6.90, 3.45, 2.20, 1.55, "a loaf of bread",
                              sub="one hand lifts it", label_size=16),
                textbox(sl, 9.30, 3.60, 2.90, 1.20,
                        "A loaf is lighter than one bag of sugar, so it must be "
                        "grams.", size=16, bold=True, color=GREEN),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 1.30, 4.75, 9.40,
                                "Jordan is right: 700 g", size=28),
                icon(sl, "tick", 10.95, 4.72, 0.72),
            )),
        ]

    return hinge(
        prs,
        "A loaf of bread: 700 g or 700 kg?",
        "Thumbs UP for Jordan, thumbs DOWN for Alex.",
        draw,
        "Matching the number and ignoring the unit",
        "Both options show 700, so the number gives students no signal and they "
        "pick whichever unit sounds more grown-up. 700 kg is about the mass of a "
        "small horse. The fix is to scale the benchmark: 700 kg means 700 bags of "
        "sugar. Once they picture that, the answer is obvious.",
        [
            "SAY:",
            "- Hinge question. A loaf of bread.",
            "- Jordan says 700 grams. Alex says 700 kilograms.",
            "- Thumbs up for Jordan, thumbs down for Alex.",
            "",
            "DO:",
            "- 15 seconds thinking time, then thumbs. Scan before you click.",
            "",
            "CLICK 1 - what 700 kilograms would actually look like.",
            "CLICK 2 - what a loaf actually feels like.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more thumb UP for Jordan.",
            "PIVOT if thumbs are split - the unit is being ignored. Use the optional",
            "re-teach slide that follows, then re-check with a pencil: 10 g or 10 kg?",
        ],
        icon_name="thumb")


def reteach_2(prs):
    def draw(sl):
        for index in range(6):
            V.packet(sl, 1.60 + index * 1.75, 2.25, 1.45, 1.60, "Sugar", "1 kg",
                     name_size=12, mass_size=14)
        textbox(sl, 11.10, 2.70, 1.60, 0.70, "... x 700", size=26, bold=True,
                color=RED, anchor=MSO_ANCHOR.MIDDLE)
        textbox(sl, 1.60, 4.05, 10.50, 0.40,
                "700 kg means 700 of these bags. That is a whole trailer load.",
                size=20, bold=True, color=RED, align=PP_ALIGN.CENTER)
        V.object_card(sl, 4.60, 4.65, 4.20, 0.85, "a loaf of bread",
                      sub="lighter than ONE bag", label_size=18)
        V.rule_banner(sl, 2.40, 5.70, 8.50,
                      "Lighter than one bag? Then it has to be grams.", size=20)
        textbox(sl, 0.95, 6.45, 11.40, 0.42,
                "Re-check together: a pencil - 10 grams or 10 kilograms?",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Scale the benchmark",
                   "Picture the number of benchmark bags the answer is claiming.",
                   draw, [
                       "SAY:",
                       "- Picture our benchmark. One bag of sugar is one kilogram.",
                       "- 700 kilograms would be 700 of those bags. A whole trailer.",
                       "- Now picture a loaf of bread. It is lighter than ONE bag.",
                       "- So it cannot be kilograms. It must be grams: 700 g.",
                       "",
                       "DO:",
                       "- Hold up the 1 kg bag and say: seven hundred of these.",
                       "- Re-check with the pencil before you move on.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "Choose the unit: a school bag", size=19,
            bold=True, color=BLACK)
    V.sort_boxes(sl, x + 0.25, y + 0.50, 4.45, 1.15,
                 "one finger -> g", ["pencil, apple"],
                 "two hands -> kg", ["school bag"], gap=0.25)
    textbox(sl, x + 0.25, y + 1.78, 4.45, 0.34,
            "Two hands, so kilograms.", size=16, bold=True, color=RED,
            align=PP_ALIGN.CENTER)
    V.benchmark_tile(sl, x + 0.90, y + 2.20, 3.15, 1.20, "Benchmark", "1 kg",
                     "bag of sugar")
    textbox(sl, x + 0.25, y + 3.50, 4.45, 0.34,
            "A school bag feels like 4 bags: about 4 kg.", size=15, color=CHALK,
            align=PP_ALIGN.CENTER)


YOU_DO = dict(
    you_do_title="Your turn: grams or kilograms",
    you_do_steps=["First: read the unit on each packet.",
                  "Next: choose g or kg.",
                  "Then: estimate with the benchmark."],
    you_do_columns=[
        ("mild", "Mild", ["Read the packets", "Sort light/heavy", "g or kg?"],
         "Enabling Scaffold - the sorting boxes are drawn."),
        ("warm", "Warm", ["Read 3 packets", "Choose g or kg x5", "1 estimate"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Order 4 masses", "Is 700 kg sensible?"],
         "Extension - benchmarks and justifying."),
    ],
    you_do_callout="Light -> g.  Heavy -> kg.  1000 g = 1 kg.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- First read the unit on each packet. Next choose g or kg for each object.",
        "- Then estimate using the benchmark, and name the benchmark in your reason.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you.",
        "- Leave the 1 kg bag on the support table so they can keep holding it.",
        "",
        "WATCH FOR:",
        "- Students who justify the unit with a benchmark. That is the SC3 move.",
    ],
)


SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Mass: Grams and Kilograms",
    header_notes=[
        "SAY:",
        "- Yesterday we compared mass with balance scales and cubes.",
        "- Today we meet the units the whole world agrees on: grams and kilograms.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 2 of 5. This moves students from informal units to standard",
        "metric units. Have ready: a 1 kg bag of sugar or rice, a 1 L water bottle,",
        "and a few empty Australian food packets showing g and kg.",
        "Choosing the unit was a 43 percent gap at mid-year, so build the benchmark",
        "feel carefully before the You Do.",
    ],
    review_focus="Analogue and Digital Time",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Reading time in two different forms.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Two clocks to read, then one to draw. Keep it brisk.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Units on the Packet",
    launch_materials="Empty food packets showing g and kg, a 1 kg bag",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard, and I need the packets.",
        "",
        "DO:",
        "- Collect a few empty Australian food packets showing g and kg: sugar,",
        "  flour, chips, Vegemite.",
        "- Have the 1 kg bag and the 1 L water bottle at the front.",
    ],
    launch=launch,
    intention="We are learning to choose grams or kilograms and estimate with a "
              "benchmark.",
    criteria=["I can read the unit (g or kg) on everyday packaging.",
              "I can choose grams or kilograms for an object.",
              "I can use a benchmark to estimate mass and explain my thinking."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is just reading a label.",
        "The second is today's threshold. The third asks for reasoning and is what",
        "the second hinge checks.",
    ],
    word_a="Gram (g)",
    word_b="Kilogram (kg)",
    mini_a=mini_gram,
    mini_b=mini_kilogram,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_gram,
    vocab_b=vocab_kilogram,
    explore_title="Choosing Grams or Kilograms",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
        "- Keep the 1 kg bag where students can pick it up.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Name your benchmark.",
    exit_questions=("Choose the best unit for a DOG. Grams or kilograms? Give one "
                    "reason.",
                    "Estimate the mass of your maths book. About how many grams?"),
    exit_blanks=["Unit / estimate: ____", "My benchmark: ____"],
    exit_size=19,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. Each one needs the benchmark you used.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: a dog is measured in kilograms - it is far too heavy for grams.",
        "A maths book is a few hundred grams; anything from about 200 g to 800 g",
        "with a named benchmark is a good answer.",
        "",
        "WATCH FOR:",
        "- Estimates with no benchmark named. That is a guess, not an estimate.",
    ],
    reflect_criteria=["I can read the unit (g or kg) on everyday packaging.",
                      "I can choose grams or kilograms for an object.",
                      "I can use a benchmark to estimate mass and explain it."],
    reflect_question="Turn and talk: name one benchmark you will remember.",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner one benchmark you will remember.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Tomorrow we read an exact mass off a real scale with labelled marks.",
    ],
    **YOU_DO
)
