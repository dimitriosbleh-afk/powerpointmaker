"""
Session 2 - Reading Between the Marks (Year 3/4, Term 3 Week 10).

Core descriptor: VC2M4M01 - use scaled instruments to interpret unmarked and
partial units. Floor: VC2M2M01 - count uniform units one at a time. Ceiling:
VC2M5M01 - choose a scale and justify it.

This is the hinge of the week and it teaches exactly one move: the gap between
two numbered marks, divided by the number of small spaces in it, is what one
space is worth. Everything else in the session is that move applied - first to
whole degrees, then to the half degrees the Level 4 elaboration names (28.5
degrees Celsius).
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, ORANGE, BLUE, WHITE, add_shape, capture, textbox,
)
import _temp_vis as V
import _cap_vis as J
from _temp_common import (
    band_panel, built, hinge, reteach, review_slide, you_do_slide, vocab_card,
)


def _space_numbers(sl, x, y, h, lo, hi, values, colour=RED, size=13,
                   box_h=0.22):
    """Count numerals beside each small space, drawn left of the tube.

    The right-hand gutter belongs to the brace, so the counting goes on the
    other side where nothing else lives.
    """
    made = []
    for index, value in enumerate(values):
        ty = V.thermo_y(y, h, lo, hi, value)
        made.append(textbox(sl, x - 0.62, ty - box_h / 2.0, 0.44, box_h,
                            str(index + 1), size=size, bold=True, color=colour,
                            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return made


# ======================================================================================
# Daily Review - Capacity: read to the nearest marking
# ======================================================================================

def daily_review(prs):
    def jug(level, hi, major, minor, unit, decimals=0):
        def draw(sl, x, y, w, h):
            return J.jug(sl, x + w / 2.0 - 0.20, y + 0.30, 1.05, 2.55, hi, major,
                         minor=minor, level=level, unit=unit, decimals=decimals,
                         label_size=12)
        return draw

    return review_slide(
        prs,
        "Daily Review: Reading a Measuring Jug",
        "Find the numbered marks first, then count the small marks. Read the "
        "level at the top of the water.",
        [
            {"q": "Read it", "a": "750 mL",
             "draw": jug(750, 1000, 250, 0, "millilitres")},
            {"q": "Read it", "a": "300 mL",
             "draw": jug(300, 500, 100, 0, "millilitres")},
            {"q": "Read it", "a": "1.5 L",
             "draw": jug(1.5, 2, 0.5, 0, "litres", decimals=1)},
            {"q": "Read it", "a": "700 mL",
             "draw": jug(700, 1000, 200, 2, "millilitres")},
        ],
        [
            "SAY:",
            "- Daily Review first. Whiteboards out.",
            "- Read the numbered marks on each jug before you look at the water.",
            "- The reading is the line at the TOP of the water.",
            "- Boards up when you have number 1.",
            "",
            "DO:",
            "- Give about 30 seconds per jug, then reveal.",
            "- Ask what the numbered marks go up in before each reveal.",
            "",
            "CLICK 1 to 4 - the readings, one jug at a time.",
            "",
            "TEACHER NOTES:",
            "Jug 4 has small marks between the numbered ones - that is the",
            "bridge into today's lesson. Name it when you reveal it.",
            "",
            "WATCH FOR:",
            "- Students who read the mark below the water and stop. The reading",
            "  is where the water surface sits, not the mark under it.",
        ],
        columns=4,
        question_size=22,
        answer_size=26,
    )


# ======================================================================================
# Number Fluency - short division with renaming, two renames
# ======================================================================================

FLUENCY_MODEL = dict(
    title="I Do: 725 divided by 5",
    icon_name="teacher",
    divisor="5",
    digits=["7", "2", "5"],
    quotient=[],
    steps=[
        {"q": (0, "1"), "rn": (1, "2"),
         "text": "7 hundreds shared by 5 is 1 hundred, with 2 hundreds left "
                 "over.",
         "flag": "RENAME: 2 hundreds become 20 tens."},
        {"q": (1, "4"), "rn": (2, "2"),
         "text": "20 tens and 2 tens is 22 tens. 22 tens shared by 5 is 4 tens, "
                 "with 2 tens left over.",
         "flag": "RENAME: 2 tens become 20 ones."},
        {"q": (2, "5"),
         "text": "20 ones and 5 ones is 25 ones. 25 shared by 5 is 5 ones."},
    ],
    answer="725 divided by 5 = 145",
    check="Check: 145 x 5 = 725.",
    note_lines=[
        "SAY:",
        "- Same set-out as yesterday, but today we rename twice.",
        "- 7 hundreds shared by 5. That is 1 hundred each, with 2 left over.",
        "- 2 hundreds become 20 tens. They join the 2 tens already there.",
        "- 22 tens shared by 5 is 4 tens, with 2 tens left over.",
        "- 2 tens become 20 ones. 25 ones shared by 5 is 5.",
        "",
        "DO:",
        "- Write it in your own book on the visualiser as you click.",
        "- Say the rename out loud both times before you reveal it.",
        "",
        "CLICK 1 - the hundreds, and the first rename.",
        "CLICK 2 - the tens, and the second rename.",
        "CLICK 3 - the ones.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Renaming happens per column, not once per question. Students who think",
        "they get one rename per question will stall in the tens.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 918 divided by 6",
    icon_name="whiteboard",
    divisor="6",
    digits=["9", "1", "8"],
    quotient=[],
    steps=[
        {"q": (0, "1"), "rn": (1, "3"),
         "text": "9 hundreds shared by 6 is 1 hundred, with 3 hundreds left "
                 "over.",
         "flag": "RENAME: 3 hundreds become 30 tens."},
        {"q": (1, "5"), "rn": (2, "1"),
         "text": "30 tens and 1 ten is 31 tens. 31 tens shared by 6 is 5 tens, "
                 "with 1 ten left over.",
         "flag": "RENAME: 1 ten becomes 10 ones."},
        {"q": (2, "3"),
         "text": "10 ones and 8 ones is 18 ones. 18 shared by 6 is 3 ones."},
    ],
    answer="918 divided by 6 = 153",
    check="Check: 153 x 6 = 918.",
    note_lines=[
        "SAY:",
        "- Your turn. Set it out on your whiteboard exactly like mine.",
        "- Two renames in this one. Say each one out loud as you write it.",
        "- Boards up when you have the whole answer.",
        "",
        "DO:",
        "- Scan every board before you click.",
        "- Reveal one step at a time so students can check their own set-out.",
        "",
        "CLICK 1 - the hundreds, and the first rename.",
        "CLICK 2 - the tens, and the second rename.",
        "CLICK 3 - the ones.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "The 1 in the tens column is the trap - students read it as 1 ten and",
        "forget the 30 tens that just arrived.",
        "",
        "WATCH FOR:",
        "- Students who divide 1 by 6, write 0, and lose the renamed tens.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Two Renames",
    worked=dict(
        divisor="5",
        digits=["8", "7", "5"],
        quotient=["1", "7", "5"],
        renames={1: "3", 2: "2"},
        answer="875 divided by 5 = 175",
        hints=["8 hundreds by 5 is 1 hundred, 3 left.",
               "RENAME: 3 hundreds become 30 tens, so 37 tens.",
               "37 tens by 5 is 7 tens, 2 tens left.",
               "RENAME: 2 tens become 20 ones. 25 by 5 = 5."],
    ),
    hint_size=12,
    questions=[
        ("693 divided by 3", "231"),
        ("756 divided by 3", "252"),
        ("618 divided by 6", "103"),
        ("952 divided by 7", "136"),
        ("744 divided by 4", "186"),
        ("837 divided by 6", "139 r 3"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books now. Copy the worked example set-out on the left.",
        "- Each question is a little harder than the one before it.",
        "- Show your renaming, not just the answer.",
        "",
        "DO:",
        "- About 6 minutes. Circulate and check set-out, not just answers.",
        "- Reveal the answers one at a time at the end.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Question 3 has a zero in the quotient - it is the one students skip.",
        "Question 6 leaves a remainder. Write it as r 3, not as a fraction.",
        "",
        "WATCH FOR:",
        "- Students who leave the zero out of 103 and write 13.",
    ],
)


# ======================================================================================
# Launch - the column stops where there is no number
# ======================================================================================

def launch(prs):
    def draw(sl):
        x, y, h = 3.05, 2.45, 3.20
        return [
            capture(sl, lambda: [shape for group in V.thermometer(
                sl, x, y, h, 0, 50, 10, minor=5, value=26, unit=None,
                label_size=15).values() for shape in group]),
            capture(sl, lambda: V.thermo_tick_marker(
                sl, x, y, h, 0, 50, 26, label="it stops here")),
            capture(sl, lambda: [
                textbox(sl, 6.00, 2.60, 6.60, 1.10,
                        "It is past 20. It is not up to 30. There is no number "
                        "printed where it stops.", size=22, color=BLACK)]),
            capture(sl, lambda: V.rule_banner(
                sl, 6.00, 3.95, 6.60, "So what do we write?", size=24, h=0.72,
                colour=V.BLUE)),
            capture(sl, lambda: V.answer_banner(
                sl, 6.00, 4.95, 6.60,
                "Today: use the small marks to find out.", size=22, h=0.72)),
        ]

    return built(
        prs, "The Column Stops Where There Is No Number", "turntalk", draw,
        [
            "SAY:",
            "- Here is a thermometer. Read the numbered marks with me.",
            "- Now look at the top of the red column. Where does it stop?",
            "- It is past 20 but it has not reached 30.",
            "- Turn and tell your partner what you would write down.",
            "- Nobody can be sure yet. That is exactly today's job.",
            "",
            "DO:",
            "- Take three or four different guesses and write them on the board.",
            "- Do not correct any of them yet. Come back to them at the end.",
            "",
            "CLICK 1 - the thermometer with its column.",
            "CLICK 2 - a marker where the column stops.",
            "CLICK 3 - why we are stuck.",
            "CLICK 4 - the question.",
            "CLICK 5 - what today gives us.",
            "",
            "TEACHER NOTES:",
            "Do not resolve this on the Launch. The whole I Do exists to answer",
            "it, and the guesses on the board become the check at the end.",
            "Some of you may remember reading between the marks on a jug last",
            "week. If this feels new, that is okay - we build it together.",
        ],
        prompt="Where does the red column stop? What would you write down?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_scale(sl, cx, top, cw, ch):
    return [s for group in V.thermometer(
        sl, cx - 0.62, top + 0.34, 1.58, 0, 40, 10, minor=5, value=None,
        w=0.44, unit=None, label_size=14).values() for s in group]


def mini_interval(sl, cx, top, cw, ch):
    x, y, h = cx - 1.05, top + 0.34, 1.58
    made = [s for group in V.thermometer(
        sl, x, y, h, 0, 40, 10, minor=2, value=None, w=0.44, unit=None,
        label_size=13).values() for s in group]
    made += V.thermo_brace(sl, x, y, h, 0, 40, 0, 5, "one step", size=14,
                           gutter=1.20)
    return made


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Scale. All the marks and numbers on the instrument, together.",
    "- Interval. The size of one step on that scale.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Have students trace one interval in the air with two fingers.",
    "",
    "TEACHER NOTES:",
    "Interval is the word that unlocks the lesson. Once students can ask what",
    "is one interval worth, they can read any scaled instrument.",
]


def vocab_scale(prs):
    def example(sl, x, y, w, h):
        made = V.thermometer(sl, x + 1.10, y + 0.14, 2.10, 0, 50, 10, minor=5,
                             value=None, unit=None, label_size=13)
        textbox(sl, x + 2.60, y + 0.60, 2.40, 1.20,
                ["numbered marks", "small marks", "and the numbers"],
                size=16, color=CHALK, space_after=8)
        return made

    def nonexample(sl, x, y, w, h):
        tube = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 2.05, y + 0.04,
                         0.44, 2.30)
        tube.fill.background()
        tube.line.color.rgb = V.GLASS_TUBE
        tube.line.width = Pt(2.5)
        ball = add_shape(sl, MSO_SHAPE.OVAL, x + 1.93, y + 2.30, 0.68, 0.68)
        ball.fill.solid()
        ball.fill.fore_color.rgb = V.MERCURY
        ball.line.color.rgb = V.GLASS_TUBE
        ball.line.width = Pt(2.0)
        textbox(sl, x + 0.35, y + 1.10, 1.55, 0.80, "no marks, no numbers",
                size=15, bold=True, color=RED, align=PP_ALIGN.RIGHT)

    return vocab_card(
        prs, "Scale",
        "A scale is all the marks and numbers on a measuring instrument, taken "
        "together.",
        ["The numbered marks tell you the values.",
         "The small marks divide each gap into equal steps."],
        ["A tube with no marks cannot be read.",
         "Without a scale you can only say hotter or colder."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A scale is all the marks and numbers, taken together.",
            "- Point at the numbered marks. Now the small ones between them.",
            "- Both parts matter. The small ones are what we use today.",
            "- Now the non-example. Why can we not read this one?",
            "",
            "DO:",
            "- Choral read the word, then the definition.",
            "- Have students find a scale on something in the room.",
            "",
            "TEACHER NOTES:",
            "Rulers, jugs, kitchen scales and thermometers all carry scales.",
            "Naming that now makes the transfer in Session 3 easy.",
        ],
    )


def vocab_interval(prs):
    def example(sl, x, y, w, h):
        made = V.thermometer(sl, x + 0.95, y + 0.14, 2.10, 0, 50, 10, minor=5,
                             value=None, unit=None, label_size=13)
        V.thermo_brace(sl, x + 0.95, y + 0.14, 2.10, 0, 50, 20, 22,
                       "one interval = 2 degrees", size=15, gutter=1.25)
        return made

    def nonexample(sl, x, y, w, h):
        for index, gap in enumerate((0.34, 0.62, 0.22, 0.80)):
            ly = y + 0.30 + sum((0.34, 0.62, 0.22, 0.80)[:index]) + index * 0.10
            line = sl.shapes.add_connector(1, Inches(x + 1.35), Inches(ly),
                                           Inches(x + 2.95), Inches(ly))
            line.line.color.rgb = V.GLASS_TUBE
            line.line.width = Pt(3.0)
        textbox(sl, x + 0.35, y + 2.30, 4.60, 0.44,
                "these steps are not equal", size=16, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Interval",
        "An interval is the size of one step on a scale. On a scale, every "
        "interval is the same size.",
        ["Each small step here is worth 2 degrees.",
         "Every step on the scale is exactly the same size."],
        ["These marks are different distances apart.",
         "Unequal steps cannot be counted, so this is not a scale."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An interval is the size of one step on a scale.",
            "- On this thermometer, one small step is worth 2 degrees.",
            "- Every step is the same size. That is what makes it countable.",
            "- Look at the non-example. Why can we not count these steps?",
            "",
            "DO:",
            "- Choral read the word, then the definition.",
            "- Have students say the sentence: one interval is worth 2 degrees.",
            "",
            "TEACHER NOTES:",
            "Equal steps is the point. Once students accept the steps are equal,",
            "dividing the gap by the number of steps makes sense.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        x, y, h = 2.30, 2.45, 3.35
        V.thermometer(sl, x, y, h, 0, 30, 10, minor=5, value=None, unit=None,
                      label_size=16)
        lines = V.space_working(10, 5, unit="degrees")

        def line(index):
            return textbox(sl, 6.30, 2.70 + index * 0.62, 6.40, 0.52,
                           lines[index], size=20,
                           bold=(index == len(lines) - 1),
                           color=GREEN if index == len(lines) - 1 else BLACK)

        return [
            capture(sl, lambda: (
                V.thermo_brace(sl, x, y, h, 0, 30, 20, 30,
                               "this gap is 10 degrees", size=15)
                + [line(0)])),
            capture(sl, lambda: (
                _space_numbers(sl, x, y, h, 0, 30, [21, 23, 25, 27, 29])
                + [line(1)])),
            capture(sl, lambda: [line(2)]),
            capture(sl, lambda: V.answer_banner(
                sl, 6.30, 4.90, 6.40, "One small space = 2 degrees C.", size=25,
                h=0.74)),
        ]

    return built(
        prs, "What Is One Small Space Worth?", "teacher", draw,
        [
            "SAY:",
            "- The numbered marks go up in tens. Between them are small marks.",
            "- Watch. I take one gap - from 20 up to 30. That gap is 10 degrees.",
            "- Now I count the small spaces inside that gap. One, two, three,",
            "  four, five.",
            "- 10 degrees shared between 5 spaces. 10 divided by 5 is 2.",
            "- So every small space on this thermometer is worth 2 degrees.",
            "",
            "DO:",
            "- Count the spaces out loud with the class, pointing at each one.",
            "- Say spaces, not marks. Five spaces means four small marks.",
            "",
            "CLICK 1 - the gap between two numbered marks.",
            "CLICK 2 - counting the small spaces inside it.",
            "CLICK 3 - the division that values one space.",
            "CLICK 4 - the answer.",
            "",
            "TEACHER NOTES:",
            "This is the one move the whole week rests on. Do not rush it.",
            "Count SPACES, not marks - miscounting by one is the most common",
            "error and it comes from counting the lines instead of the gaps.",
        ],
        prompt="First job on any scale: work out what one small space is worth.",
    )


def i_do_2(prs):
    def draw(sl):
        x, y, h = 2.30, 2.45, 3.35
        V.thermometer(sl, x, y, h, 0, 30, 10, minor=5, value=26, unit=None,
                      label_size=16)
        lines = [
            "Step 1. One small space is worth 2 degrees.",
            "Step 2. Find the numbered mark below. That is 20.",
            "Step 3. Count the spaces up to the column: 3.",
            "Step 4. 3 spaces x 2 degrees = 6. 20 + 6 = 26.",
        ]
        steps = []
        for index, text in enumerate(lines):
            steps.append(capture(sl, lambda index=index, text=text: [
                textbox(sl, 6.30, 2.55 + index * 0.72, 6.40, 0.68, text,
                        size=19, color=BLACK)]))
        steps.insert(2, capture(sl, lambda: _space_numbers(
            sl, x, y, h, 0, 30, [21, 23, 25])))
        steps.append(capture(sl, lambda: V.answer_banner(
            sl, 6.30, 5.55, 6.40, "The temperature is 26 degrees C.", size=25,
            h=0.74)))
        return steps

    return built(
        prs, "Reading a Level Between the Marks", "teacher", draw,
        [
            "SAY:",
            "- Same thermometer. Now the column stops between two numbers.",
            "- Step 1. We already know one small space is 2 degrees.",
            "- Step 2. Find the numbered mark below the column. Twenty.",
            "- Step 3. Count the spaces from 20 up to the column. Three.",
            "- Step 4. Three spaces at 2 degrees each is 6. Twenty plus six.",
            "- Twenty-six degrees Celsius.",
            "",
            "DO:",
            "- Point at each space as you count it.",
            "- Write the four steps in your own book on the visualiser.",
            "",
            "CLICK 1 - step 1, what one space is worth.",
            "CLICK 2 - step 2, the numbered mark below.",
            "CLICK 3 - counting the spaces up.",
            "CLICK 4 - step 3, the count.",
            "CLICK 5 - step 4, the multiplication and the addition.",
            "CLICK 6 - the reading.",
            "",
            "TEACHER NOTES:",
            "Always count UP from the numbered mark below. Counting down from",
            "the mark above works too, but mixing the two is where students",
            "lose track.",
        ],
        prompt="Four steps, every time. Copy them into your book.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "4 C"), ("B", "5 C"), ("C", "20 C"), ("D", "80 C")]

    def draw(sl):
        x, y, h = 1.35, 2.35, 2.55
        V.thermometer(sl, x, y, h, 0, 80, 20, minor=4, value=None, unit=None,
                      label_size=13)
        for index, (letter, text) in enumerate(options):
            ox = 4.90 + index * 2.05
            V.panel(sl, ox, 2.40, 1.85, 1.10, fill=V.PALE_BLUE, line=BLUE,
                    line_w=1.25)
            textbox(sl, ox + 0.08, 2.46, 0.50, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            textbox(sl, ox + 0.08, 2.86, 1.70, 0.48, text, size=24, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 4.90 + 2.05 + 0.925, 2.95, 1.98, 1.24, color=GREEN)]
                + V.answer_banner(sl, 4.90, 3.70, 7.90,
                                  "B - one small space is 5 degrees C.",
                                  size=24, h=0.68))),
            capture(sl, lambda: (
                V.thermo_brace(sl, x, y, h, 0, 80, 0, 20, "gap = 20", size=14)
                + [textbox(sl, 4.90, 4.52, 7.90, 0.78,
                           "The gap is 20 degrees and it holds 4 small spaces. "
                           "20 divided by 4 = 5.", size=19, color=BLACK)])),
        ]

    return hinge(
        prs, "What is ONE small space worth on this thermometer?",
        "The numbered marks go up in twenties. Write A, B, C or D on your board.",
        draw,
        "Counting the spaces instead of dividing",
        "Students who choose A counted 4 small spaces and wrote 4. The number "
        "of spaces is not the value of a space - you still have to divide the "
        "gap by it.",
        [
            "SAY:",
            "- Look at the scale. What do the numbered marks go up in?",
            "- Now count the small spaces in one gap.",
            "- What is ONE of those spaces worth? Write the letter.",
            "- Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "- Ask a student who chose B to say the division out loud.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the gap, and the division that values one space.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        x, y, h = 2.10, 2.40, 2.95
        V.thermometer(sl, x, y, h, 0, 20, 10, minor=2, value=None, unit=None,
                      label_size=16)
        V.thermo_brace(sl, x, y, h, 0, 20, 0, 10, "gap = 10 degrees", size=16)
        _space_numbers(sl, x, y, h, 0, 20, [2.5, 7.5], size=18)
        textbox(sl, 6.20, 2.55, 6.40, 1.80,
                ["The gap is 10 degrees.",
                 "It holds 2 small spaces.",
                 "10 shared between 2 is 5."],
                size=24, color=BLACK, space_after=12)
        V.answer_banner(sl, 6.20, 4.60, 6.40, "One space = 5 degrees C.",
                        size=26, h=0.76)
        textbox(sl, 6.20, 5.55, 6.40, 0.80,
                "Count the SPACES, not the lines. Two spaces means one small "
                "mark in the middle.", size=18, color=CHALK)

    return reteach(
        prs, "Count the Spaces, Then Share",
        "Only one small mark this time. Put a finger on each space as we count.",
        draw,
        [
            "SAY:",
            "- Easier scale. One small mark, so two spaces.",
            "- Finger on the first space. One. Finger on the second. Two.",
            "- The whole gap is 10 degrees, shared between 2 equal spaces.",
            "- 10 shared between 2 is 5. So one space is 5 degrees.",
            "",
            "DO:",
            "- Do it with fingers on the board before you say any numbers.",
            "- Then hide the answer and ask them to do it again out loud.",
            "",
            "TEACHER NOTES:",
            "Pitched at the Level 2 floor: count equal units one at a time.",
            "The whole fix is counting gaps rather than lines. Two lines have",
            "one space between them, not two.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    cards = [("Thermometer A", 35, 0, 50, 10, 2, "35 degrees C",
              "spaces of 5"),
             ("Thermometer B", 65, 0, 100, 20, 4, "65 degrees C",
              "spaces of 5"),
             ("Thermometer C", 28.5, 26, 30, 1, 2, "28.5 degrees C",
              "spaces of 0.5")]

    def draw(sl):
        steps = []
        for index, (title, value, lo, hi, major, minor, answer, note) in \
                enumerate(cards):
            cx = 0.75 + index * 4.10
            V.thermo_card(sl, cx, 2.10, 3.70, 3.35, title, value, lo, hi, major,
                          minor=minor, label_size=13)
            steps.append(capture(
                sl, lambda cx=cx, answer=answer, note=note: (
                    V.answer_banner(sl, cx + 0.12, 5.58, 3.46, answer, size=20,
                                    h=0.60)
                    + [textbox(sl, cx + 0.12, 6.24, 3.46, 0.36, note, size=16,
                               bold=True, color=CHALK,
                               align=PP_ALIGN.CENTER)])))
        return steps

    return built(
        prs, "We Do: Work Out the Spaces First", "whiteboard", draw,
        [
            "SAY:",
            "- Three thermometers. Same four steps every time.",
            "- First job: what is one small space worth? Work that out first.",
            "- Then find the numbered mark below and count up.",
            "- Write your reading on your board, with the unit.",
            "",
            "DO:",
            "- Do A with the class, thinking out loud. Then B and C in pairs.",
            "- Boards up before each reveal.",
            "",
            "CLICK 1 - thermometer A.",
            "CLICK 2 - thermometer B.",
            "CLICK 3 - thermometer C.",
            "",
            "TEACHER NOTES:",
            "C is the important one: the numbered marks go up in ones, so a",
            "space is half a degree and the reading is 28.5 degrees C. That is",
            "exactly the part unit the curriculum names.",
            "",
            "WATCH FOR:",
            "- Students who write 28 and a half as 28 1/2. Accept it, then show",
            "  them 28.5 - that is how a thermometer reading is written.",
        ],
        prompt="Step 1 every time: what is one small space worth?",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "28 C"), ("B", "28.5 C"), ("C", "29 C"), ("D", "285 C")]

    def draw(sl):
        x, y, h = 1.35, 2.35, 2.55
        V.thermometer(sl, x, y, h, 26, 30, 1, minor=2, value=28.5, unit=None,
                      label_size=13)
        for index, (letter, text) in enumerate(options):
            ox = 4.90 + index * 2.05
            V.panel(sl, ox, 2.40, 1.85, 1.10, fill=V.PALE_BLUE, line=BLUE,
                    line_w=1.25)
            textbox(sl, ox + 0.08, 2.46, 0.50, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            textbox(sl, ox + 0.08, 2.86, 1.70, 0.48, text, size=22, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 4.90 + 2.05 + 0.925, 2.95, 1.98, 1.24, color=GREEN)]
                + V.answer_banner(sl, 4.90, 3.70, 7.90, "B - 28.5 degrees C.",
                                  size=24, h=0.68))),
            capture(sl, lambda: (
                V.thermo_brace(sl, x, y, h, 26, 30, 28, 28.5,
                               "half of one degree", size=14)
                + [textbox(sl, 4.90, 4.52, 7.90, 0.78,
                           "The numbered marks go up in ones, and one small "
                           "space is half a degree.", size=19, color=BLACK)])),
        ]

    return hinge(
        prs, "The column stops on the small mark between 28 and 29. What is it?",
        "Work out what one small space is worth first. Write A, B, C or D.",
        draw,
        "Rounding up to the nearest numbered mark",
        "Students who choose C think a thermometer can only show whole numbers, "
        "so they push the reading up to 29. Point at the small mark: it is a "
        "real value, not a rounding line.",
        [
            "SAY:",
            "- Look at this scale carefully. What do the numbered marks go up in?",
            "- Ones. So what is the small space between them worth?",
            "- Now read the column. Write the letter on your board.",
            "- Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "- Ask a student who chose B how they knew it was a half.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the half-degree space that proves it.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        x, y, h = 2.10, 2.40, 2.95
        V.thermometer(sl, x, y, h, 30, 32, 1, minor=2, value=31.5, unit=None,
                      label_size=18)
        V.thermo_brace(sl, x, y, h, 30, 32, 31, 31.5, "half a degree", size=16)
        textbox(sl, 6.20, 2.55, 6.40, 1.80,
                ["The numbered marks go up in ones.",
                 "One small mark sits half way between them.",
                 "Half way between 31 and 32 is 31 and a half."],
                size=21, color=BLACK, space_after=10)
        V.answer_banner(sl, 6.20, 4.70, 6.40, "We write it as 31.5 degrees C.",
                        size=24, h=0.76)
        textbox(sl, 6.20, 5.62, 6.40, 0.70,
                "A thermometer can show halves. It does not have to land on a "
                "whole number.", size=18, color=CHALK)

    return reteach(
        prs, "Half Way Between Two Marks",
        "When the mark sits exactly half way, the reading is a half.",
        draw,
        [
            "SAY:",
            "- The numbered marks go up in ones this time.",
            "- There is one small mark between each pair. Where does it sit?",
            "- Exactly half way. So it is worth half a degree.",
            "- The column is on that mark, so the reading is 31 and a half.",
            "- We write that as 31 point 5 degrees Celsius.",
            "",
            "DO:",
            "- Say half way with a chopping motion between the two numbers.",
            "- Have students say 31.5 out loud twice.",
            "",
            "TEACHER NOTES:",
            "Pitched at the Level 2 floor: half of a known unit, no division.",
            "If a student writes 31 and a half in words, accept it and then",
            "show the decimal form beside it.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _you_do_worked(sl, px, py):
    x, y, h = px + 0.52, py + 0.16, 1.80
    V.thermometer(sl, x, y, h, 0, 30, 10, minor=5, value=26, unit=None,
                  label_size=12)
    V.steps_strip(sl, px + 2.05, py + 0.16, 2.80,
                  ["Gap 10, 5 spaces, so 2 each.",
                   "Mark below the column: 20.",
                   "Count up: 3 spaces = 6.",
                   "20 + 6 = 26."], size=12, h=0.44, gap=0.08)
    textbox(sl, px + 0.22, py + 2.76, 4.60, 0.46, "Answer: 26 degrees C",
            size=22, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 3.24, 4.60, 0.34,
            "Write all four steps, not just the answer.",
            size=13, color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    # Every scale here divides cleanly, and none carries more than six labels.
    readings = [(24, 0, 30, 10, 5), (45, 0, 60, 20, 4), (14, 0, 20, 10, 5),
                (36, 30, 40, 5, 5)]

    def mild(sl, x, y, w, h):
        made = []
        for index, (value, lo, hi, major, minor) in enumerate(readings):
            cx = x + 0.42 + index * 1.62
            made.append(textbox(sl, cx - 0.52, y + 0.02, 1.55, 0.30,
                                "(%s)" % "abcd"[index], size=15, bold=True,
                                color=CHALK, align=PP_ALIGN.CENTER))
            made += [s for group in V.thermometer(
                sl, cx, y + 0.36, 1.05, lo, hi, major, minor=minor, value=value,
                w=0.34, unit=None, label_size=10).values() for s in group]
        return made

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) The gap is 20 degrees with 4 small spaces. What "
                         "is one space worth?",
                         "(f) The gap is 5 degrees with 5 small spaces. What is "
                         "one space worth?",
                         "(g) Marks go up in tens, 2 spaces in each gap. The "
                         "column is one space above 40. Read it."],
                        size=15, color=BLACK, space_after=6)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Between the Marks",
        ["Value one space", "Find the mark below", "Count up", "Add"],
        "Worked example - set it out like this", _you_do_worked,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Read each thermometer",
             "draw": mild, "h": 2.72},
            {"tier": "warm", "label": "Part 2", "blurb": "Value the space first",
             "draw": warm, "h": 2.10},
        ],
        "Show the four steps for every reading.",
        [
            "SAY:",
            "- Your turn now, in your grid book.",
            "- Look at the worked example on the left. Copy those four steps.",
            "- Part 1 is reading. Part 2 asks for the value of one space first.",
            "- Everyone starts at Part 1.",
            "",
            "DO:",
            "- 10 minutes across both Your Turn slides.",
            "- Print the Enabling Scaffold for anyone who needs the steps",
            "  pre-drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) 24 degrees C, (b) 45 degrees C,",
            "(c) 14 degrees C, (d) 36 degrees C.",
            "Part 2 answers: (e) 5 degrees. (f) 1 degree. (g) 45 degrees C.",
            "",
            "WATCH FOR:",
            "- Students who skip straight to counting spaces from zero. The",
            "  count starts at the numbered mark BELOW the column.",
        ],
    )


def _you_do_2_worked(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.36,
            "New move: half degrees.", size=16, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)
    x, y, h = px + 0.52, py + 0.42, 1.65
    V.thermometer(sl, x, y, h, 26, 30, 1, minor=2, value=28.5, unit=None,
                  label_size=12)
    textbox(sl, px + 2.05, py + 0.50, 2.80, 1.70,
            ["Marks go up in 1.", "2 spaces in each gap.",
             "1 divided by 2 = 0.5.", "Half a degree per space."],
            size=13, color=BLACK, space_after=6)
    textbox(sl, px + 0.22, py + 2.86, 4.60, 0.44, "Answer: 28.5 degrees C",
            size=21, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 3.32, 4.60, 0.32,
            "Write halves as .5, not as a fraction.", size=13, color=CHALK,
            align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(h) Marks go up in ones with 2 spaces in each gap. "
                         "The column is one space above 21. Read it.",
                         "(i) Write these as decimals: 19 and a half, 3 and a "
                         "half, 40 and a half degrees.",
                         "(j) Is 24.5 C closer to 24 C or to 25 C? Explain."],
                        size=15, color=BLACK, space_after=6)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(k) A thermometer runs 0 to 60 with a mark every 3. "
                         "The column is 2 marks above 30. What is the reading?",
                         "(l) Design a scale for a fish tank that must show "
                         "quarter degrees between 22 and 26. Justify it.",
                         "(m) Kim reads 4 spaces above 20 as 24 on a scale "
                         "where a space is 5. What went wrong, and what is the "
                         "real reading?"],
                        size=15, color=BLACK, space_after=6)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Half Degrees and Harder Scales",
        ["Read the tip box", "Value one space", "Write it as a decimal"],
        "New move - half degrees", _you_do_2_worked,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Halves and decimals",
             "draw": warm, "h": 2.20},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: design and justify", "draw": spicy, "h": 2.62},
        ],
        "Show your working for every reading, then write the unit.",
        [
            "SAY:",
            "- Move to this slide when you have finished Parts 1 and 2.",
            "- The tip box on the left teaches something new: half degrees.",
            "- When the marks go up in ones and there is one space between them,",
            "  that space is worth half a degree.",
            "- The Extension asks you to design and justify, not just read.",
            "",
            "DO:",
            "- Point out the tip box before anyone starts the Extension.",
            "- Print the Extension sheet for students who want more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (h) 21.5 degrees C. (i) 19.5, 3.5, 40.5.",
            "(j) closer to 25 - it is exactly half way, so we round up by",
            "convention; accept either with a reason.",
            "Extension answers: (k) 36 degrees C. (l) marks every 0.25 from 22",
            "to 26, because a fish tank only moves a few degrees. (m) Kim",
            "counted the spaces as 1 degree each; the real reading is 40",
            "degrees C.",
            "",
            "WATCH FOR:",
            "- Students who write 28 1/2 rather than 28.5. Both are correct, but",
            "  a thermometer reading is written as a decimal.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Temperature: Reading Between the Marks",
    header_notes=[
        "SAY:",
        "- Yesterday every reading landed on a number.",
        "- Today the column stops between the numbers. We work out what to write.",
        "",
        "TEACHER NOTES:",
        "Term 3 Week 10, Session 2 of 3. This is the hinge of the week - Session",
        "3 assumes students can value one small space before they read it.",
        "One move only: gap divided by the number of small spaces.",
        "If you are short of time, protect the I Do and the We Do.",
    ],
    review_focus="Capacity: Read to the Nearest Marking",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Reading a measuring jug.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Capacity unit. Keep it brisk and low stakes.",
        "Jug 4 has unmarked small spaces - that is deliberate. It is the bridge",
        "into today's new learning.",
    ],
    reviews=[daily_review],
    fluency_focus="Short Division with Renaming",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Where There Is No Number",
    launch_materials="A thermometer, and yesterday's five benchmark temperatures",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your partner.",
        "",
        "DO:",
        "- Have yesterday's five benchmark temperatures still visible.",
        "- Keep a real thermometer on the bench if you have one.",
    ],
    launch=launch,
    intention="We are learning to read a temperature that sits between the "
              "numbered marks.",
    criteria=["I can count the small spaces between two numbered marks.",
              "I can work out what one small space is worth.",
              "I can read and write a temperature that sits between the marks."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is counting.",
        "The second is the whole lesson. The third is what both hinges check.",
    ],
    word_a="Scale",
    word_b="Interval",
    mini_a=mini_scale,
    mini_b=mini_interval,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_scale,
    vocab_b=vocab_interval,
    explore_title="Reading Between the Marks",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, then your grid book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the four steps pre-drawn.",
        "- Everyone else works straight off the Your Turn slides.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show how you know.",
    exit_questions=("The numbered marks go up in 10 and there are 5 small "
                    "spaces in each gap. What is one space worth?",
                    "A column stops exactly half way between 30 and 32. What "
                    "is the temperature? Explain."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=17,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. Each one needs a reason as well as an answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them",
        "  up.",
        "",
        "TEACHER NOTES:",
        "Answers: 2 degrees C, because 10 divided by 5 is 2. 31 degrees C,",
        "because half of the 2-degree gap from 30 to 32 is 1 degree.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who answer 31.5 have",
        "  assumed the half must be a half degree rather than half the gap.",
    ],
    reflect_criteria=["I can count the small spaces between two numbered marks.",
                      "I can work out what one small space is worth.",
                      "I can read a temperature that sits between the marks."],
    reflect_question="Turn and talk: what is the first question you ask when "
                     "you meet a new scale?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner your first question on a new scale.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: what is one small space worth?",
        "Tomorrow we use all of it - comparing, ordering and finding the",
        "change between two readings.",
    ],
)
