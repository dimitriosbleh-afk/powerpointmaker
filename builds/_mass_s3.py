"""Week 8, Session 3 - Reading Scales with Labelled Marks (Year 3/4)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, number_line, numbox,
    step_chip, textbox, vocab_card,
)
import _mass_vis as V
from _mass_common import built, hinge, reteach

SESSION = 3


# ======================================================================================
# Daily Review - mental addition strategies
# ======================================================================================

def dr_model(prs):
    def draw(sl):
        textbox(sl, 1.10, 2.35, 4.60, 0.80, "8 + 7 = ?", size=48, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                step_chip(sl, 1.10, 3.45, "Step 1"),
                textbox(sl, 2.60, 3.52, 3.30, 0.80,
                        "I know the double: 7 + 7 = 14.", size=19, color=BLACK),
                V.cubes_row(sl, 6.90, 2.45, 7, cell=0.44, per_row=7, gap=0.08),
                V.cubes_row(sl, 6.90, 3.05, 7, cell=0.44, per_row=7, gap=0.08),
                textbox(sl, 10.90, 2.62, 1.80, 0.50, "7 + 7 = 14", size=20,
                        bold=True, color=ORANGE, anchor=MSO_ANCHOR.MIDDLE),
            )),
            capture(sl, lambda: (
                step_chip(sl, 1.10, 4.40, "Step 2"),
                textbox(sl, 2.60, 4.47, 3.30, 0.80,
                        "8 is one more than 7, so add one more.", size=19,
                        color=BLACK),
                V.cubes_row(sl, 6.90, 3.65, 1, cell=0.44, per_row=1, fill=BLUE),
                textbox(sl, 7.50, 3.72, 2.60, 0.40, "one more", size=18, bold=True,
                        color=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 1.10, 5.45, 5.10, "8 + 7 = 15", size=30),
                V.rule_banner(sl, 6.90, 5.45, 5.40,
                              "Near doubles: use the double you know.", size=19),
            )),
        ]

    return built(prs, "Daily Review: use a smart strategy", "teacher", draw, [
        "SAY:",
        "- Daily Review. Adding with a strategy, not by counting on your fingers.",
        "- Watch me do 8 plus 7.",
        "- I already know a double: seven plus seven is fourteen.",
        "- Eight is one more than seven, so I add one more. Fifteen.",
        "",
        "DO:",
        "- Point to the two rows of seven, then to the extra cube.",
        "",
        "CLICK 1 - the double 7 + 7 = 14.",
        "CLICK 2 - one more cube.",
        "CLICK 3 - the answer and the strategy name.",
        "",
        "TEACHER NOTES:",
        "Naming the strategy matters as much as getting the answer. Ask which",
        "strategy, not just what the answer is.",
    ], prompt="Which strategy could you use: bridge to 10, doubles or near doubles?")


def dr_turn_a(prs):
    def draw(sl):
        textbox(sl, 1.10, 2.35, 4.40, 0.80, "28 + 7 = ?", size=44, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)
        line = number_line(sl, 6.30, 4.70, 5.90, ["28", "30", "35"],
                           jumps=[(0, 1, "+2"), (1, 2, "+5")])
        return [
            capture(sl, lambda: (
                step_chip(sl, 1.10, 3.55, "Step 1"),
                textbox(sl, 2.60, 3.62, 3.10, 0.80,
                        "Bridge to 10 first: 28 + 2 = 30.", size=19, color=BLACK),
            )) + line["jumps"][0],
            capture(sl, lambda: (
                step_chip(sl, 1.10, 4.55, "Step 2"),
                textbox(sl, 2.60, 4.62, 3.10, 0.80,
                        "7 splits into 2 and 5. Add the other 5.", size=19,
                        color=BLACK),
            )) + line["jumps"][1],
            capture(sl, lambda: V.answer_banner(sl, 1.10, 5.70, 5.10, "28 + 7 = 35",
                                                size=30)),
        ]

    return built(prs, "Your turn: 28 + 7", "whiteboard", draw, [
        "SAY:",
        "- Your turn on your whiteboard. 28 plus 7.",
        "- Pick a smart strategy. Write the strategy as well as the answer.",
        "",
        "DO:",
        "- 45 seconds, then chin it. Ask two students which strategy they used.",
        "",
        "CLICK 1 - bridge to the next ten.",
        "CLICK 2 - add what is left of the 7.",
        "CLICK 3 - the answer.",
        "",
        "WATCH FOR:",
        "- Students counting on by ones. Prompt: what is the nearest ten?",
    ], prompt="Bridge to 10: how much gets you from 28 to 30?")


def dr_turn_b(prs):
    def draw(sl):
        textbox(sl, 1.10, 2.35, 4.40, 0.80, "47 + 9 = ?", size=44, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)
        line = number_line(sl, 6.30, 4.70, 5.90, ["47", "56", "57"],
                           jumps=[(0, 2, "+10"), (2, 1, "-1")])
        return [
            capture(sl, lambda: (
                step_chip(sl, 1.10, 3.55, "Step 1"),
                textbox(sl, 2.60, 3.62, 3.10, 0.80,
                        "9 is nearly 10. Add 10 first: 47 + 10 = 57.", size=19,
                        color=BLACK),
            )) + line["jumps"][0],
            capture(sl, lambda: (
                step_chip(sl, 1.10, 4.55, "Step 2"),
                textbox(sl, 2.60, 4.62, 3.10, 0.80,
                        "That is one too many, so take 1 back off.", size=19,
                        color=BLACK),
            )) + line["jumps"][1],
            capture(sl, lambda: V.answer_banner(sl, 1.10, 5.70, 5.10, "47 + 9 = 56",
                                                size=30)),
        ]

    return built(prs, "Your turn: 47 + 9", "whiteboard", draw, [
        "SAY:",
        "- One more. 47 plus 9.",
        "- Nine is nearly ten, so there is a shortcut here.",
        "",
        "DO:",
        "- 45 seconds, then chin it.",
        "",
        "CLICK 1 - add 10.",
        "CLICK 2 - take 1 back off.",
        "CLICK 3 - the answer.",
        "",
        "WATCH FOR:",
        "- Boards showing 57. They added 10 and forgot to take the 1 back.",
    ], prompt="Add 10 then take 1: why does that work for + 9?")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 815 ÷ 6",
    icon_name="teacher",
    divisor="6",
    digits=["8", "1", "5"],
    quotient=["1", "3", "5"],
    steps=[
        dict(q=(0, "1"),
             text="8 hundreds divided by 6 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="Rename them into the tens column. 20 tens and 1 ten is 21 tens."),
        dict(q=(1, "3"),
             text="21 tens divided by 6 is 3 tens. 3 tens are left over."),
        dict(rn=(2, "3"), flag="3 tens become 30 ones",
             text="Rename them into the ones column. 30 ones and 5 ones is 35 ones."),
        dict(q=(2, "5"), rem=(3, "5"),
             text="35 ones divided by 6 is 5 ones, with 5 ones left over."),
    ],
    answer="815 ÷ 6 = 135 r 5",
    check="Check: 135 x 6 = 810, and 810 + 5 = 815",
    note_lines=[
        "SAY:",
        "- Watch me. 815 shared into 6 equal groups.",
        "- Same routine every day. H, T, O over the dividend, start on the left.",
        "- Whatever is left over gets RENAMED into the next column.",
        "",
        "CLICK 1 - 8 hundreds divided by 6 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so tens holds 21.",
        "CLICK 3 - 21 tens divided by 6 is 3 tens, 3 tens left.",
        "CLICK 4 - rename 3 tens as 30 ones, so ones holds 35.",
        "CLICK 5 - 35 ones divided by 6 is 5 ones, remainder 5.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. Keep the pace brisk - this is automaticity work,",
        "not new teaching.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 729 ÷ 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["7", "2", "9"],
    quotient=["1", "8", "2"],
    steps=[
        dict(q=(0, "1"),
             text="7 hundreds divided by 4 is 1 hundred. 3 hundreds are left over."),
        dict(rn=(1, "3"), flag="3 hundreds become 30 tens",
             text="30 tens and 2 tens is 32 tens."),
        dict(q=(1, "8"), text="32 tens divided by 4 is 8 tens. Nothing left over."),
        dict(q=(2, "2"), rem=(3, "1"),
             text="9 ones divided by 4 is 2 ones, with 1 one left over."),
    ],
    answer="729 ÷ 4 = 182 r 1",
    check="Check: 182 x 4 = 728, and 728 + 1 = 729",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 729 shared into 4 equal groups.",
        "- Set out the division bracket and write H, T, O on top.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click.",
        "",
        "CLICK 1 - 7 hundreds divided by 4 is 1 hundred, 3 hundreds left.",
        "CLICK 2 - rename 3 hundreds as 30 tens, so tens holds 32.",
        "CLICK 3 - 32 tens divided by 4 is 8 tens, nothing left.",
        "CLICK 4 - 9 ones divided by 4 is 2 ones, remainder 1.",
        "CLICK 5 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards with no small renamed digit. Ask where the leftover went.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="6",
        digits=["8", "1", "5"],
        quotient=["1", "3", "5"],
        renames={1: "2", 2: "3"},
        remainder="5",
        answer="815 ÷ 6 = 135 r 5",
        hints=["8 hundreds divided by 6 is 1 hundred, 2 left over.",
               "Rename 2 hundreds as 20 tens, so tens holds 21.",
               "Rename 3 tens as 30 ones, so ones holds 35."],
    ),
    questions=[
        ("848 ÷ 4", "212"),
        ("651 ÷ 3", "217"),
        ("928 ÷ 8", "116"),
        ("743 ÷ 6", "123 r 5"),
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

SX, SY, SW = 1.70, 3.60, 9.90


def launch(prs):
    def draw(sl):
        strip = V.scale_strip(sl, SX, SY, SW, 0, 1000, 100, unit="g", pointer=700,
                              label_size=14)
        return [
            strip["base"],
            capture(sl, lambda: textbox(
                sl, 1.70, 4.30, 9.90, 0.40,
                "The labelled numbers go up in 100 g each time.", size=21,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)),
            strip["pointer"],
            capture(sl, lambda: V.rule_banner(
                sl, 2.60, 5.55, 8.10,
                "Find what one mark is worth, then read the pointer.", size=21)),
        ]

    return built(prs, "What does this scale read?", "whiteboard", draw, [
        "SAY:",
        "- Here is a scale, like the one on a kitchen scale stretched out straight.",
        "- What numbers can you see? What is the gap between each labelled number?",
        "- Now the arrow. Write what the scale reads on your whiteboard.",
        "",
        "DO:",
        "- Take whiteboard answers before you click the third time.",
        "",
        "CLICK 1 - the scale.",
        "CLICK 2 - the size of one gap.",
        "CLICK 3 - the arrow.",
        "CLICK 4 - the two-step routine we will use all lesson.",
        "",
        "WATCH FOR:",
        "- Students who read the labelled mark straight off. They are ready.",
        "- Students who write 7. They are reading the mark's position, not its value.",
    ], prompt="Write what the scale reads on your whiteboard.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_scale(sl, cx, cy, cw, ch):
    V.scale_strip(sl, cx - 1.80, cy + 0.95, 3.60, 0, 400, 100, unit=None,
                  label_size=13)
    textbox(sl, cx - 2.00, cy + 1.60, 4.00, 0.34, "the line of marks we read",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_interval(sl, cx, cy, cw, ch):
    V.scale_strip(sl, cx - 1.80, cy + 0.95, 3.60, 0, 400, 100, unit=None,
                  label_size=13)
    V.gap_brace(sl, cx - 1.80, cy + 1.30, 3.60, 0, 400, 100, 200, "100 g")
    textbox(sl, cx - 2.00, cy + 1.98, 4.00, 0.34, "the gap between two marks",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words for reading any scale.",
    "- A scale is the whole line of marks we read.",
    "- An interval is the gap between two marks.",
    "- Our first job on any scale is to find what one interval is worth.",
    "",
    "DO:",
    "- Point to the whole line, then to just one gap, as you say each word.",
    "- Choral response on each word, twice.",
]


def vocab_scale(prs):
    def example(sl, x, y):
        V.scale_strip(sl, x + 0.50, y + 0.75, 4.30, 0, 500, 100, unit="g",
                      label_size=13)
        textbox(sl, x + 0.20, y + 1.30, 4.90, 0.34,
                "Numbers, marks and a unit. That is a scale.", size=15, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V._line(sl, x + 0.50, y + 0.75, x + 4.80, y + 0.75, color=CHALK, width=3.0)
        textbox(sl, x + 0.20, y + 1.30, 4.90, 0.68,
                "A plain line with no marks and no numbers is not a scale. There is "
                "nothing to read.", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Scale",
        "The line of marks and numbers we read a measurement from.",
        ["Marks, numbers and a unit.", "0, 100, 200, 300 ... in g."],
        ["A bare line tells you", "nothing. No marks, no reading."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Scale. Say it with me.",
            "- A scale is the line of marks and numbers we read from.",
            "- Every scale has three things: marks, numbers, and a unit.",
            "- Without the marks there is nothing to read.",
            "",
            "DO:",
            "- Run a finger along the whole scale as you say the word.",
            "",
            "WATCH FOR:",
            "- Students who read the number but never check the unit.",
        ])


def vocab_interval(prs):
    def example(sl, x, y):
        V.scale_strip(sl, x + 0.50, y + 0.62, 4.30, 0, 500, 100, unit="g",
                      label_size=13)
        V.gap_brace(sl, x + 0.50, y + 0.98, 4.30, 0, 500, 100, 200, "100 g",
                    depth=0.26)
        textbox(sl, x + 0.20, y + 1.68, 4.90, 0.34,
                "100 to 200 is ONE gap.", size=16, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.scale_strip(sl, x + 0.50, y + 0.62, 4.30, 0, 500, 100, unit="g",
                      label_size=13)
        V.ring(sl, V.strip_x(x + 0.50, 4.30, 0, 500, 200), y + 0.50, 0.36, 0.38)
        textbox(sl, x + 0.20, y + 1.68, 4.90, 0.34,
                "This is one MARK, not a gap.", size=16, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Interval",
        "The gap between two marks on a scale. Every gap is the same size.",
        ["From 100 to 200 is one", "interval, worth 100 g."],
        ["A mark is a line on the", "scale. A gap is the space between."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Interval. Say it with me.",
            "- An interval is the gap between two marks.",
            "- On this scale, one interval is worth 100 grams.",
            "- The first job on any scale is: what is one interval worth?",
            "",
            "DO:",
            "- Point to a mark, then to the gap, so the difference is clear.",
            "",
            "WATCH FOR:",
            "- Students who count marks instead of gaps. That comes back tomorrow.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    x, y, w = 5.60, 3.30, 6.90

    def draw(sl):
        V.scale_strip(sl, x, y, w, 0, 500, 100, unit="g", pointer=400,
                      label_size=15)
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 2.90, 0.80,
                        "What is one mark worth?", size=19, color=BLACK),
                V.gap_brace(sl, x, y + 0.42, w, 0, 500, 100, 200, "100 g"),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.20, "Step 2"),
                textbox(sl, 2.45, 3.27, 2.90, 0.80,
                        "Count up from 0 to the arrow.", size=19, color=BLACK),
            )) + [s for hop in V.hops(sl, x, y, w, 0, 500, 100, to_value=400,
                                      label_fmt=lambda v: "%d" % v) for s in hop],
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.20, "Step 3"),
                textbox(sl, 2.45, 4.27, 2.90, 0.80,
                        "100, 200, 300, 400.", size=19, color=BLACK),
                V.answer_banner(sl, 0.95, 5.20, 4.40, "400 g", size=30),
            )),
            capture(sl, lambda: V.rule_banner(
                sl, 5.60, 5.60, 6.90,
                "Find one mark first. Then read the pointer.", size=20)),
        ]

    return built(prs, "Watch me: read the scale", "teacher", draw, [
        "SAY:",
        "- Watch me read this scale. The labelled marks are 0, 100, 200, 300 and on.",
        "- Job one: what is one mark worth? The gap from 100 to 200 is 100 grams.",
        "- Job two: count up from zero to the arrow.",
        "- One hundred, two hundred, three hundred, four hundred.",
        "- The mass is 400 grams.",
        "",
        "DO:",
        "- Point to two marks and say: one hundred grams apart.",
        "- Trace your finger from 0 up to the arrow as you count aloud.",
        "",
        "CLICK 1 - what one mark is worth.",
        "CLICK 2 - counting up in hundreds.",
        "CLICK 3 - the reading.",
        "CLICK 4 - the two-step routine.",
        "",
        "TEACHER NOTES:",
        "Model the two steps in that order every single time. Students who read the",
        "pointer before finding the interval get it wrong tomorrow.",
    ], prompt="Two jobs on any scale: find one mark, then read the pointer.")


def i_do_2(prs):
    def draw(sl):
        V.dial(sl, 9.60, 4.15, 1.90, 0, 500, 100, value=300, unit="grams (g)")
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 3.90, 0.80,
                        "Kitchen scales are usually round, but it is the same "
                        "scale.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.20, "Step 2"),
                textbox(sl, 2.45, 3.27, 3.90, 0.80,
                        "These marks are 100 g apart too: 0, 100, 200 and on.",
                        size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.20, "Step 3"),
                textbox(sl, 2.45, 4.27, 3.90, 0.80,
                        "Follow the needle out to the mark it points at.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.20, 5.40, "300 g", size=30),
                V.rule_banner(sl, 0.95, 6.05, 5.40,
                              "A dial is a scale bent into a circle.", size=19),
            )),
        ]

    return built(prs, "Watch me: the same skill on a round dial", "teacher", draw, [
        "SAY:",
        "- The same idea works on a round dial.",
        "- These marks are 100 grams apart too: zero, one hundred, two hundred.",
        "- The needle points at 300. So the mass is 300 grams.",
        "",
        "DO:",
        "- Trace the needle out from the middle to the mark it lands on.",
        "- If you have a real kitchen scale, put something on it and read it together.",
        "",
        "CLICK 1 - a dial is still a scale.",
        "CLICK 2 - the marks are still 100 g apart.",
        "CLICK 3 - follow the needle out.",
        "CLICK 4 - the reading, and the rule.",
        "",
        "TEACHER NOTES:",
        "The point here is transfer: the two-step routine does not change just",
        "because the scale is curved.",
    ], prompt="Same two jobs. What has changed, and what has not?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    x, y, w = 1.30, 3.20, 10.70

    def draw(sl):
        V.scale_strip(sl, x, y, w, 0, 1000, 100, unit="g", pointer=700,
                      label_size=14)
        return [
            capture(sl, lambda: V.gap_brace(sl, x, y + 0.42, w, 0, 1000, 100, 200,
                                            "one mark = 100 g")),
            [s for hop in V.hops(sl, x, y, w, 0, 1000, 100, to_value=700,
                                 label_fmt=lambda v: "%d" % v) for s in hop],
            capture(sl, lambda: (
                V.answer_banner(sl, 3.60, 4.35, 5.20, "700 g", size=30),
                icon(sl, "tick", 9.00, 4.32, 0.72),
            )),
        ]

    return hinge(
        prs,
        "What does this scale read?",
        "The marks are 100 g apart. Write the mass the arrow points to.",
        draw,
        "Writing 7 instead of 700 g",
        "The arrow sits on the seventh mark, so students report the mark's position "
        "rather than its value. Every mark is worth 100 g, so seven of them is "
        "700 g. Send them back to the interval: what is ONE mark worth? Then count "
        "up in that unit, and finish with the unit written on.",
        [
            "SAY:",
            "- Whiteboards up. The marks are 100 grams apart.",
            "- The arrow points to a mark. What mass does the scale read?",
            "- Write the number AND the unit.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - what one mark is worth.",
            "CLICK 2 - counting up in hundreds to the arrow.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 700 g. Move to the We Do.",
            "PIVOT if boards show 7 - the interval has been skipped. Use the",
            "optional re-teach slide that follows, then re-check on a new scale.",
        ])


def reteach_1(prs):
    def draw(sl):
        x, y, w = 1.60, 3.60, 10.10
        V.scale_strip(sl, x, y, w, 0, 700, 100, unit="g", pointer=700)
        V.hops(sl, x, y, w, 0, 700, 100, label_fmt=lambda v: "%d" % v)
        V.rule_banner(sl, 2.40, 4.70, 8.50,
                      "Each hop is 100 g. Seven hops is 700 g.", size=21)
        textbox(sl, 1.60, 5.45, 10.10, 0.45,
                "100, 200, 300, 400, 500, 600, 700.", size=24, bold=True,
                color=BLUE, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 6.20, 11.40, 0.45,
                "Re-check together: hop to a new arrow. What does it read?",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Hop along the scale",
                   "Think of the scale as a number line you hop along in 100s.",
                   draw, [
                       "SAY:",
                       "- Another way in. The scale is just a number line.",
                       "- Each hop from one mark to the next is 100 grams.",
                       "- Start at zero and hop to the arrow, counting out loud.",
                       "- One hundred, two hundred ... seven hundred. Seven hops.",
                       "",
                       "DO:",
                       "- Hop your finger along the marks and count with the class.",
                       "- Re-check on a new arrow before you move on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.scale_strip(sl, 0.95, 3.10, 4.70, 0, 500, 100, unit="g", pointer=200,
                      label_size=13)
        textbox(sl, 0.95, 3.70, 4.70, 0.34, "Done for you: this one reads 200 g",
                size=16, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.dial(sl, 8.60, 3.95, 1.70, 0, 500, 100, value=400, unit="g")
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.55, "Step 1"),
                textbox(sl, 2.45, 4.62, 3.20, 0.80,
                        "What is one mark worth on the dial?", size=19,
                        color=BLACK),
                textbox(sl, 10.70, 3.15, 2.10, 0.60, "100 g apart", size=18,
                        bold=True, color=ORANGE),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 5.50, "Step 2"),
                textbox(sl, 2.45, 5.57, 3.20, 0.80,
                        "Follow the needle out to its mark.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(sl, 7.20, 6.05, 4.80,
                                                "The dial reads 400 g", size=26)),
        ]

    return built(prs, "Together: read the dial", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. On the left, the straight scale reads 200 grams.",
        "- That one is done for you.",
        "- On the right, read the dial. Same two jobs.",
        "- What is one mark worth? Then where does the needle point?",
        "",
        "DO:",
        "- 90 seconds with a partner, then cold call two pairs.",
        "- Ask for the interval first, then the reading.",
        "",
        "CLICK 1 - one mark is 100 g.",
        "CLICK 2 - follow the needle.",
        "CLICK 3 - the reading.",
        "",
        "WATCH FOR:",
        "- Pairs who name the interval before reading. That is the habit we want.",
    ], prompt="With your partner: find one mark first, then read the needle.",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    x, y, w = 1.30, 3.30, 6.30

    def draw(sl):
        V.scale_strip(sl, x, y, w, 0, 3, 1, unit="kg", pointer=2, label_size=18)
        return [
            capture(sl, lambda: (
                V.ring(sl, x - 0.45, y - 0.23, 0.86, 0.62),
                textbox(sl, x, y + 0.52, w, 0.36,
                        "The unit printed on this scale is kg.", size=18, bold=True,
                        color=RED, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.benchmark_tile(sl, 8.30, 2.15, 2.10, 1.45, "Sense check", "2 kg",
                                 "two bags of sugar"),
                textbox(sl, 10.62, 2.55, 2.00, 1.15,
                        "2 g would be two paperclips - far too light for this "
                        "scale.", size=16, color=BLACK),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 1.30, 4.45, 6.30, "It reads 2 kilograms",
                                size=28),
                icon(sl, "tick", 7.90, 4.42, 0.72),
            )),
        ]

    return hinge(
        prs,
        "2 grams or 2 kilograms?",
        "Thumbs UP for kilograms, thumbs DOWN for grams.",
        draw,
        "Reading the number and ignoring the unit",
        "Students go straight to the needle and report the number, because on every "
        "scale so far the unit has been grams. The unit is printed once, at the end "
        "of the scale, and it is easy to skip. Make it job zero: find the unit "
        "before you find the interval, and say the unit out loud with the number.",
        [
            "SAY:",
            "- Hinge question. Look carefully at this scale before you answer.",
            "- The pointer is on the 2 mark.",
            "- Does it read 2 grams or 2 kilograms? Thumbs up for kilograms.",
            "",
            "DO:",
            "- 15 seconds thinking time, then thumbs. Scan before you click.",
            "",
            "CLICK 1 - the unit printed on the scale.",
            "CLICK 2 - a sense check against the benchmark.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more thumb UP for kilograms.",
            "PIVOT if thumbs go down - the unit is being ignored. Use the optional",
            "re-teach slide that follows, then re-check with the pointer on 3.",
        ],
        icon_name="thumb")


def reteach_2(prs):
    def draw(sl):
        V.sort_box(sl, 1.40, 2.20, 4.90, 1.55, "Job 1: find the UNIT",
                   ["Is the scale in g or in kg?", "It is printed on the scale."],
                   V.PALE_RED, RED, size=17)
        V.sort_box(sl, 7.00, 2.20, 4.90, 1.55, "Job 2: read the NUMBER",
                   ["Where does the needle point?", "Say the unit with the number."],
                   V.PALE_BLUE, BLUE, size=17)
        V.scale_strip(sl, 2.20, 4.50, 8.90, 0, 3, 1, unit="kg", pointer=2,
                      label_size=18)
        V.rule_banner(sl, 2.40, 5.15, 8.50,
                      "kg on the scale, needle on 2, so 2 kilograms.", size=20)
        textbox(sl, 0.95, 5.95, 11.40, 0.45,
                "Re-check together: same scale, needle on 3. What does it read?",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Unit first, number second",
                   "Two jobs, always in this order. Never skip job 1.",
                   draw, [
                       "SAY:",
                       "- First job on any scale: find the unit. Is it g or kg?",
                       "- Second job: read the number the needle points to.",
                       "- This scale says kg, and the needle is on 2. Two kilograms.",
                       "- A bag of sugar is 1 kg, so 2 kg is two of them. That feels",
                       "  about right.",
                       "",
                       "DO:",
                       "- Point to the unit label first, then the number, every time.",
                       "- Re-check with the needle on 3 before you move on.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "What does this scale read?", size=19,
            bold=True, color=BLACK)
    V.scale_strip(sl, x + 0.45, y + 1.05, 4.05, 0, 500, 100, unit="g", pointer=300,
                  label_size=12)
    V.gap_brace(sl, x + 0.45, y + 1.42, 4.05, 0, 500, 100, 200, "100 g")
    textbox(sl, x + 0.25, y + 2.00, 4.45, 0.34,
            "1. The unit is g.   2. One mark = 100 g.", size=15, color=RED,
            align=PP_ALIGN.CENTER)
    textbox(sl, x + 0.25, y + 2.42, 4.45, 0.34,
            "3. Count up: 100, 200, 300.", size=15, color=RED,
            align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.60, y + 2.90, 3.75, "300 g", size=24, h=0.62)


YOU_DO = dict(
    you_do_title="Your turn: reading mass scales",
    you_do_steps=["First: find the unit.",
                  "Next: work out what one mark is worth.",
                  "Then: read the pointer."],
    you_do_columns=[
        ("mild", "Mild", ["One mark = ?", "Read 4 pointers"],
         "Enabling Scaffold - the counting is started for you."),
        ("warm", "Warm", ["Read 5 scales", "2 in kg", "Match to objects"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Mixed g and kg", "Design your own scale"],
         "Extension - mixed units and reasoning."),
    ],
    you_do_callout="Unit first. Then one mark. Then the pointer.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Write what one mark is worth before you read any pointer.",
        "- Every answer needs a unit written on it.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you and",
        "  skip-count the first scale aloud together.",
        "- Circulate and check the interval is written down before the reading.",
        "",
        "WATCH FOR:",
        "- Answers with no unit. Ask: 300 what?",
    ],
)


SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Mass: Reading Scales with Labelled Marks",
    header_notes=[
        "SAY:",
        "- Yesterday we chose grams or kilograms and estimated with benchmarks.",
        "- Today we read the exact mass off a real scale.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 3 of 5. Reading labelled scales was the cohort's strongest",
        "area at mid-year, so move briskly and use it to build confidence before",
        "tomorrow's harder between-the-marks work.",
        "Have an analogue kitchen scale at the front for a quick demo if you have",
        "one. The printed scales do the teaching, so a class set is not needed.",
    ],
    review_focus="Mental Addition Strategies",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Adding with a smart strategy.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Naming the strategy matters as much as the answer. Ask which one they used.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: What Does the Scale Read?",
    launch_materials="An analogue kitchen scale for a quick demo",
    launch_notes=[
        "SAY:",
        "- For the Launch you just need your whiteboard.",
        "",
        "DO:",
        "- If you have a kitchen scale, have it at the front to demonstrate.",
        "- Print the practice sheet before the lesson.",
    ],
    launch=launch,
    intention="We are learning to read mass on a scale with labelled markings.",
    criteria=["I can find what one labelled mark is worth.",
              "I can read the mass when the pointer is on a mark.",
              "I can read mass in grams and in kilograms."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone. The second is today's",
        "threshold. The third is the one the second hinge checks - reading the unit.",
    ],
    word_a="Scale",
    word_b="Interval",
    mini_a=mini_scale,
    mini_b=mini_interval,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_scale,
    vocab_b=vocab_interval,
    explore_title="Reading Scales with Labelled Marks",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Write the unit every time.",
    exit_questions=("A scale has marks 100 g apart. The arrow is on the 5th mark "
                    "after 0. What does it read?",
                    "A scale is labelled in kg. The needle is on 3. What does it "
                    "read, and how do you know?"),
    exit_blanks=["Reading: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two readings. Write the unit on both of them.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 500 g - five marks of 100 g each. 3 kg - the unit is printed on",
        "the scale, so the number is read in kilograms.",
        "",
        "WATCH FOR:",
        "- Question 1 answered as 5. The mark's position is not its value.",
        "- Question 2 answered as 3 g. The unit was not checked.",
    ],
    reflect_criteria=["I can find what one labelled mark is worth.",
                      "I can read the mass when the pointer is on a mark.",
                      "I can read mass in grams and in kilograms."],
    reflect_question="Turn and talk: what is the FIRST thing to check on any scale?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner the first thing to check on any scale.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Tomorrow the pointer lands BETWEEN the marks. That was the largest gap at",
        "mid-year, so note who is still shaky on the interval today.",
    ],
    **YOU_DO
)
