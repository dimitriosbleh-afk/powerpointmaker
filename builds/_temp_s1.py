"""
Session 1 - Reading a Thermometer (Year 3/4, Term 3 Week 10).

Core descriptor: VC2M3M02 - measure and compare using instruments with
labelled markings. Floor: VC2M2M01 - compare and order by how hot or cold.
Ceiling: VC2M5M01 - choose a sensible instrument and scale.

Every reading in this session lands ON a labelled mark. Reading between the
marks is Session 2's whole job, so it is deliberately kept out of here - what
Session 1 has to establish is that a thermometer is a number line standing up,
and that degrees Celsius is the unit.
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, ORANGE, BLUE, WHITE, add_shape, capture, textbox,
)
import _temp_vis as V
from _temp_common import (
    band_panel, built, hinge, reteach, review_slide, you_do_slide, vocab_card,
)


# ======================================================================================
# Daily Review - Mass: whole and part units
# ======================================================================================

def daily_review(prs):
    def dial(value, hi, major, minor, unit, decimals=0):
        def draw(sl, x, y, w, h):
            return V.dial(sl, x + w / 2.0, y + 1.52, 1.34, 0, hi, major,
                          value=value, minor=minor, unit=unit, decimals=decimals,
                          label_size=12)
        return draw

    return review_slide(
        prs,
        "Daily Review: Reading Mass on a Kitchen Scale",
        "Find the numbered marks first, then count the small marks. Write whole "
        "units like 560 g, or whole and part units like 2.5 kg.",
        [
            {"q": "Read it", "a": "600 g",
             "draw": dial(600, 800, 200, 2, "grams")},
            {"q": "Read it", "a": "550 g",
             "draw": dial(550, 800, 200, 4, "grams")},
            {"q": "Read it", "a": "2.5 kg",
             "draw": dial(2.5, 3, 1, 2, "kg")},
            {"q": "Read it", "a": "4.5 kg",
             "draw": dial(4.5, 5, 1, 2, "kg")},
        ],
        [
            "SAY:",
            "- Daily Review first. Whiteboards out.",
            "- These are kitchen scales. The needle points at the mass.",
            "- Read the numbered marks around the dial before you count.",
            "- Boards up when you have number 1.",
            "",
            "DO:",
            "- Give about 30 seconds per dial, then reveal.",
            "- Ask one student what the small marks are worth before each reveal.",
            "",
            "CLICK 1 to 4 - the readings, one dial at a time.",
            "",
            "TEACHER NOTES:",
            "Dial 1 small marks are 100 g. Dial 2 small marks are 50 g. Dials 3",
            "and 4 have small marks worth half a kilogram.",
            "Dials 3 and 4 are the part-unit ones - 2.5 kg, not 2 kg and a bit.",
            "",
            "WATCH FOR:",
            "- Students who read the numbered mark below the needle and stop.",
            "  Point back at the small marks between the numbers.",
        ],
        columns=4,
        question_size=22,
        answer_size=26,
    )


# ======================================================================================
# Number Fluency - short division with renaming, one rename
# ======================================================================================

FLUENCY_MODEL = dict(
    title="I Do: 456 divided by 3",
    icon_name="teacher",
    divisor="3",
    digits=["4", "5", "6"],
    quotient=[],
    steps=[
        {"q": (0, "1"), "rn": (1, "1"),
         "text": "Hundreds first. 4 hundreds shared by 3 is 1 hundred, with 1 "
                 "hundred left over.",
         "flag": "RENAME: 1 hundred becomes 10 tens."},
        {"q": (1, "5"),
         "text": "The 10 tens join the 5 tens, so now there are 15 tens. 15 tens "
                 "shared by 3 is 5 tens."},
        {"q": (2, "2"),
         "text": "Ones last. 6 ones shared by 3 is 2 ones."},
    ],
    answer="456 divided by 3 = 152",
    check="Check: 152 x 3 = 456.",
    note_lines=[
        "SAY:",
        "- Watch how I set this out. H, T and O sit over the dividend.",
        "- Hundreds first. 4 hundreds shared between 3 is 1 hundred each.",
        "- There is 1 hundred left over. I do not throw it away - I rename it.",
        "- 1 hundred becomes 10 tens. Those 10 tens join the 5 tens already there.",
        "- 15 tens shared by 3 is 5 tens. Then the ones.",
        "",
        "DO:",
        "- Write it in your own book on the visualiser as you click.",
        "- Point at the column heading each time you move right.",
        "",
        "CLICK 1 - the hundreds, and the rename.",
        "CLICK 2 - the tens.",
        "CLICK 3 - the ones.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, not carry. The digit does not move - it changes unit.",
        "Call it the division bracket, not the bus stop.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 384 divided by 3",
    icon_name="whiteboard",
    divisor="3",
    digits=["3", "8", "4"],
    quotient=[],
    steps=[
        {"q": (0, "1"),
         "text": "Hundreds first. 3 hundreds shared by 3 is 1 hundred. Nothing "
                 "left over."},
        {"q": (1, "2"), "rn": (2, "2"),
         "text": "8 tens shared by 3 is 2 tens, with 2 tens left over.",
         "flag": "RENAME: 2 tens become 20 ones."},
        {"q": (2, "8"),
         "text": "The 20 ones join the 4 ones, so 24 ones. 24 shared by 3 is 8."},
    ],
    answer="384 divided by 3 = 128",
    check="Check: 128 x 3 = 384.",
    note_lines=[
        "SAY:",
        "- Your turn. Set it out on your whiteboard exactly like mine.",
        "- Start in the hundreds. Work right, one column at a time.",
        "- Boards up when you have the whole answer.",
        "",
        "DO:",
        "- Scan every board before you click.",
        "- Reveal one step at a time so students can check their own set-out.",
        "",
        "CLICK 1 - the hundreds.",
        "CLICK 2 - the tens, and the rename.",
        "CLICK 3 - the ones.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "The rename here is in the tens, not the hundreds. Ask students to say",
        "out loud what 2 tens become before you reveal click 3.",
        "",
        "WATCH FOR:",
        "- Students who write the leftover beside the quotient instead of",
        "  renaming it into the next column.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Short Division",
    worked=dict(
        divisor="4",
        digits=["8", "5", "2"],
        quotient=["2", "1", "3"],
        renames={2: "1"},
        answer="852 divided by 4 = 213",
        hints=["8 hundreds by 4 is 2 hundreds.",
               "5 tens by 4 is 1 ten, with 1 ten left over.",
               "RENAME: 1 ten becomes 10 ones, so 12 ones.",
               "12 ones by 4 is 3 ones."],
    ),
    hint_size=12,
    questions=[
        ("963 divided by 3", "321"),
        ("848 divided by 4", "212"),
        ("852 divided by 4", "213"),
        ("728 divided by 4", "182"),
        ("375 divided by 3", "125"),
        ("574 divided by 2", "287"),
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
        "Questions 1 and 2 need no renaming. Questions 3 to 5 need one rename.",
        "Question 6 needs two renames - that is the stretch.",
        "",
        "WATCH FOR:",
        "- Students who stop renaming once they meet a column that divides",
        "  exactly. The renaming is per column, not per question.",
    ],
)


# ======================================================================================
# Launch - hotter and colder is not enough
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.object_card(
                sl, 1.30, 2.40, 3.20, 1.35, "Jug A", sub="feels cold",
                fill=V.PALE_BLUE, line=V.COLD, label_size=24)),
            capture(sl, lambda: V.object_card(
                sl, 5.20, 2.40, 3.20, 1.35, "Jug B", sub="feels warm",
                fill=V.PALE_RED, line=V.WARM, label_size=24)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.30, 4.10, 7.10,
                "Which is hotter? Easy. But HOW MUCH hotter?", size=20, h=0.62,
                colour=V.BLUE)),
            capture(sl, lambda: (
                [s for group in V.thermometer(
                    sl, 10.35, 2.55, 2.70, 0, 50, 10, minor=2, value=None,
                    label_size=13).values() for s in group]
                + [textbox(sl, 8.90, 5.95, 3.90, 0.40,
                           "We need a number, and a tool.", size=17, bold=True,
                           color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: V.answer_banner(
                sl, 1.30, 5.00, 7.10,
                "How hot something is = its TEMPERATURE.", size=21, h=0.66)),
        ]

    return built(
        prs, "How Hot Is It, Exactly?", "turntalk", draw,
        [
            "SAY:",
            "- I have two jugs of water here. Feel the outside of each one.",
            "- Turn and tell your partner which one is hotter.",
            "- Everyone agrees. Now here is the hard question: how much hotter?",
            "- Hands up if you can tell me a number. That is the problem.",
            "",
            "DO:",
            "- Have a jug of cold water and a jug of warm water on the bench.",
            "- Let four or five students touch each jug while you talk.",
            "- Do not name degrees yet. Let them feel the gap first.",
            "",
            "CLICK 1 - the cold jug.",
            "CLICK 2 - the warm jug.",
            "CLICK 3 - the question we cannot answer by touching.",
            "CLICK 4 - the tool that answers it.",
            "CLICK 5 - the word we are learning today.",
            "",
            "TEACHER NOTES:",
            "Touch tells us hotter or colder. It cannot tell us how much. That",
            "gap is the reason a thermometer exists - say it in those words.",
            "Some of you may remember reading a measuring jug last week. This is",
            "the same skill standing up.",
        ],
        prompt="Touch both jugs. Which one is hotter? Now - how much hotter?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_temperature(sl, cx, top, cw, ch):
    return [s for group in V.thermometer(
        sl, cx - 0.62, top + 0.34, 1.58, 0, 40, 10, value=30, w=0.44,
        unit=None, label_size=14).values() for s in group]


def mini_celsius(sl, cx, top, cw, ch):
    made = textbox(sl, cx - 1.40, top + 0.42, 2.80, 0.90, "24 C", size=54,
                   bold=True, color=V.WARM, align=PP_ALIGN.CENTER)
    ring = add_shape(sl, MSO_SHAPE.DONUT, cx + 0.32, top + 0.50, 0.24, 0.24)
    ring.fill.solid()
    ring.fill.fore_color.rgb = V.WARM
    ring.line.fill.background()
    caption = textbox(sl, cx - 1.60, top + 1.48, 3.20, 0.40,
                      "twenty-four degrees Celsius", size=15, bold=True,
                      color=CHALK, align=PP_ALIGN.CENTER)
    return [made, ring, caption]


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Temperature. The thermometer shows how hot or cold something is.",
    "- Degrees Celsius. That is the unit, and this little circle is its symbol.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Have students draw the degree symbol in the air with one finger.",
    "",
    "TEACHER NOTES:",
    "The degree symbol is a small raised circle, written before the capital C.",
    "Students often write it on the line like a full stop - model it high.",
]


def vocab_temperature(prs):
    def example(sl, x, y, w, h):
        for index, (value, label) in enumerate(((10, "a cold morning"),
                                                (32, "a hot afternoon"))):
            V.thermo_card(sl, x + 0.55 + index * 2.20, y + 0.05, 1.95, 2.70,
                          label, value, 0, 40, 10, label_size=11,
                          title_size=14,
                          fill=V.PALE_BLUE if value < 20 else V.PALE_RED,
                          line=V.COLD if value < 20 else V.WARM)

    def nonexample(sl, x, y, w, h):
        V.object_card(sl, x + 0.35, y + 0.55, 2.10, 1.35, "2 litres",
                      sub="how much it holds", fill=V.PALE_BLUE, line=V.GREY,
                      label_size=22)
        V.object_card(sl, x + 2.80, y + 0.55, 2.10, 1.35, "500 g",
                      sub="how heavy it is", fill=V.PALE_BLUE, line=V.GREY,
                      label_size=22)
        textbox(sl, x + 0.35, y + 2.10, 4.55, 0.40,
                "these measure other things, not heat", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Temperature",
        "Temperature is how hot or cold something is. We measure it with a "
        "thermometer.",
        ["Both thermometers show a temperature.",
         "The higher the red column, the hotter it is."],
        ["Litres measure capacity. Grams measure mass.",
         "Neither of them tells you how hot something is."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Temperature is how hot or cold something is.",
            "- Look at the two thermometers. Which morning would need a jumper?",
            "- The higher the red column, the hotter it is.",
            "- Now the non-example. Why is 2 litres not a temperature?",
            "",
            "DO:",
            "- Choral read the word, then the definition.",
            "- Point at the top of each red column as you compare them.",
            "",
            "TEACHER NOTES:",
            "The non-example matters because students have just finished mass",
            "and capacity. Name the attribute out loud each time: how much it",
            "holds, how heavy it is, how hot it is.",
        ],
    )


def vocab_celsius(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.45, 4.90, 1.00, "22 C", size=64, bold=True,
                color=V.WARM, align=PP_ALIGN.CENTER)
        ring = add_shape(sl, MSO_SHAPE.DONUT, x + 3.02, y + 0.58, 0.28, 0.28)
        ring.fill.solid()
        ring.fill.fore_color.rgb = V.WARM
        ring.line.fill.background()
        textbox(sl, x + 0.20, y + 1.58, 4.90, 0.40,
                "read it: twenty-two degrees Celsius", size=17, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        V.digital_readout(sl, x + 1.55, y + 2.08, 2.20, 0.64, "22.0 C", size=26,
                          label=None)

    def nonexample(sl, x, y, w, h):
        for index, (text, why) in enumerate((("22 cm", "that is a length"),
                                             ("22 kg", "that is a mass"))):
            cx = x + 0.35 + index * 2.45
            V.object_card(sl, cx, y + 0.55, 2.10, 1.35, text, sub=why,
                          fill=V.PALE_RED, line=V.GREY, label_size=26)
        textbox(sl, x + 0.35, y + 2.10, 4.55, 0.40,
                "same number, wrong unit", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Degrees Celsius",
        "Degrees Celsius is the unit we use for temperature. We write it with a "
        "small raised circle and a capital C.",
        ["The circle sits high, before the capital C.",
         "A digital thermometer shows the same unit."],
        ["The number 22 on its own does not tell you what was measured.",
         "The unit is what says this is a temperature."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Degrees Celsius is the unit for temperature.",
            "- The symbol is a small raised circle, then a capital C.",
            "- Read it with me: twenty-two degrees Celsius.",
            "- Now look at 22 cm and 22 kg. Same number. Different measurements.",
            "",
            "DO:",
            "- Choral read the unit twice.",
            "- Have students write the symbol on their whiteboard and hold it up.",
            "",
            "TEACHER NOTES:",
            "Insist on the unit from today. A bare number is not an answer this",
            "week - that habit is what Session 3 depends on.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        # Each click has to DRAW its own shapes - capture only sees what is
        # added inside its own call, so the three groups are three separate
        # thermometer() calls with the already-drawn parts turned off.
        x, y, h = 3.55, 2.55, 3.20

        def tube():
            return V.thermometer(sl, x, y, h, 0, 50, 10, value=None,
                                 labels=False, ticks=False, unit=None)["body"]

        def scale():
            parts = V.thermometer(sl, x, y, h, 0, 50, 10, minor=2, value=None,
                                  body=False, unit=None, label_size=15)
            return parts["scale"] + parts["minor"]

        def rise():
            made = V.thermometer(sl, x, y, h, 0, 50, 10, value=30, body=False,
                                 labels=False, ticks=False,
                                 unit=None)["column"]
            made += V.thermo_tick_marker(sl, x, y, h, 0, 50, 30,
                                         label="the column stops here")
            return made

        return [
            capture(sl, tube),
            capture(sl, scale),
            capture(sl, rise),
            capture(sl, lambda: [
                textbox(sl, 6.20, 2.70, 6.40, 1.05,
                        "Step 1. Find the numbered marks. They go up in tens.",
                        size=19, color=BLACK)]),
            capture(sl, lambda: [
                textbox(sl, 6.20, 3.75, 6.40, 1.05,
                        "Step 2. Find the top of the red column. It is level "
                        "with the 30 mark.", size=19, color=BLACK)]),
            capture(sl, lambda: V.answer_banner(
                sl, 6.20, 4.95, 6.40, "The temperature is 30 degrees C.",
                size=25, h=0.72)),
        ]

    return built(
        prs, "A Thermometer is a Number Line Standing Up", "teacher", draw,
        [
            "SAY:",
            "- Here is an empty thermometer. Just the glass tube and the bulb.",
            "- Now the scale. Read the numbers with me: zero, ten, twenty...",
            "- Watch. The liquid rises up the tube as it gets hotter.",
            "- Where does the column stop? Level with the thirty.",
            "- So the temperature is thirty degrees Celsius.",
            "",
            "DO:",
            "- Turn the slide sideways in the air with your hand as you say",
            "  number line standing up.",
            "- Run your finger up the scale from zero as you read it.",
            "",
            "CLICK 1 - the empty tube.",
            "CLICK 2 - the scale.",
            "CLICK 3 - the red column rising.",
            "CLICK 4 - step 1, find the numbered marks.",
            "CLICK 5 - step 2, find the top of the column.",
            "CLICK 6 - the reading.",
            "",
            "TEACHER NOTES:",
            "We read the TOP of the column, not the middle and not the bulb.",
            "Every reading today lands exactly on a numbered mark. Reading",
            "between the marks is tomorrow's whole lesson - do not go there yet.",
        ],
        prompt="Watch the thermometer build. Where do we read it?",
    )


def i_do_2(prs):
    items = [("0 C", "water freezes"), ("10 C", "a cold morning"),
             ("20 C", "a comfortable room"), ("37 C", "your body"),
             ("100 C", "water boils")]

    def draw(sl):
        steps = []
        for index, (value, caption) in enumerate(items):
            steps.append(capture(sl, lambda index=index: V.benchmark_strip(
                sl, 0.70 + index * 2.44, 2.65, 2.28, 1.85, [items[index]],
                size=15, value_size=30)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.70, 4.90, 11.90,
            "Know these five, and you can tell straight away if a reading makes "
            "sense.", size=20, h=0.66, colour=V.BLUE)))
        steps.append(capture(sl, lambda: [
            textbox(sl, 0.70, 5.72, 11.90, 0.86,
                    "So 45 degrees C for a classroom cannot be right - that is "
                    "hotter than the hottest day Melbourne has ever had.",
                    size=19, bold=True, color=GREEN, align=PP_ALIGN.CENTER)]))
        return steps

    return built(
        prs, "Five Temperatures Worth Knowing By Heart", "teacher", draw,
        [
            "SAY:",
            "- Zero degrees. Water freezes. Ice.",
            "- Ten degrees. A cold Melbourne morning. You want a jumper.",
            "- Twenty degrees. A comfortable room. About like right now.",
            "- Thirty-seven degrees. That is you. Your body sits at 37.",
            "- One hundred degrees. Water boils.",
            "- These five are your rulers. Use them to check any reading.",
            "",
            "DO:",
            "- Have students hold a hand to their own forehead on 37.",
            "- Ask what today feels like against 10 and 20 before the last click.",
            "",
            "CLICK 1 - zero, water freezes.",
            "CLICK 2 - ten, a cold morning.",
            "CLICK 3 - twenty, a comfortable room.",
            "CLICK 4 - thirty-seven, your body.",
            "CLICK 5 - one hundred, water boils.",
            "CLICK 6 - why we learn them.",
            "CLICK 7 - a reading that fails the check.",
            "",
            "TEACHER NOTES:",
            "These five benchmarks do the work all week. Come back to them every",
            "time a student gives an answer that is out by a factor of ten.",
        ],
        prompt="These five are the ones to remember. They are your rulers.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "3 C"), ("B", "30 C"), ("C", "35 C"), ("D", "20 C")]

    def draw(sl):
        x, y, h = 1.35, 2.45, 2.60
        V.thermometer(sl, x, y, h, 0, 50, 10, minor=2, value=30, unit=None,
                      label_size=13)
        for index, (letter, text) in enumerate(options):
            ox = 4.90 + index * 2.05
            V.panel(sl, ox, 2.50, 1.85, 1.10, fill=V.PALE_BLUE, line=BLUE,
                    line_w=1.25)
            textbox(sl, ox + 0.08, 2.56, 0.50, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            textbox(sl, ox + 0.08, 2.96, 1.70, 0.48, text, size=24, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 4.90 + 2.05 + 0.925, 3.05, 1.98, 1.24, color=GREEN)]
                + V.answer_banner(sl, 4.90, 3.80, 7.90, "B - it is 30 degrees C.",
                                  size=24, h=0.68))),
            capture(sl, lambda: (
                V.thermo_tick_marker(sl, x, y, h, 0, 50, 30)
                + [textbox(sl, 4.90, 4.62, 7.90, 0.78,
                           "The top of the column is level with the 30 mark. The "
                           "numbers go up in tens, not ones.", size=19,
                           color=BLACK)])),
        ]

    return hinge(
        prs, "What temperature is the thermometer showing?",
        "Look at the top of the red column. Write A, B, C or D on your board.",
        draw,
        "Counting the marks instead of reading them",
        "Students who choose A counted three numbered marks above zero and wrote "
        "3. Send them back to the numbers themselves: each mark is worth 10, so "
        "the third one is 30, not 3.",
        [
            "SAY:",
            "- Look at the thermometer. Find the top of the red column.",
            "- Which option matches it? Write the letter on your board.",
            "- Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "- Ask one student who chose B to explain how they knew.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - why: the column is level with the 30 mark.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        x, y, h = 2.10, 2.45, 3.10
        V.thermometer(sl, x, y, h, 0, 50, 10, value=20, unit=None,
                      label_size=15)
        V.thermo_brace(sl, x, y, h, 0, 50, 0, 10, "one mark = 10 degrees",
                       size=16)
        textbox(sl, 5.90, 2.60, 6.70, 2.10,
                ["Count the numbered marks out loud, starting at zero.",
                 "Zero.  Ten.  Twenty.",
                 "Stop where the red column stops."],
                size=21, color=BLACK, space_after=12)
        V.answer_banner(sl, 5.90, 4.90, 6.70, "This one reads 20 degrees C.",
                        size=25, h=0.72)
        textbox(sl, 5.90, 5.80, 6.70, 0.70,
                "Each numbered mark is worth 10, so we count 10, 20 - not 1, 2.",
                size=18, color=CHALK)

    return reteach(
        prs, "Count the Marks Out Loud",
        "Put your finger on zero. Now count up the marks with me.",
        draw,
        [
            "SAY:",
            "- Finger on zero. Now count with me, one mark at a time.",
            "- Ten. Twenty. Stop - the red column stops here.",
            "- So this thermometer reads twenty degrees Celsius.",
            "- Say it with me: twenty degrees Celsius.",
            "",
            "DO:",
            "- Have every student point at the board and count with you twice.",
            "- Then hide the answer and ask them to read it again.",
            "",
            "TEACHER NOTES:",
            "Pitched at the Level 2 floor: count the marks one at a time with",
            "the values already printed beside them.",
            "The whole fix is counting in tens rather than counting marks.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    # Six labelled marks is the most that stays readable in a card this size,
    # so A tops out at 25 rather than running 0 to 50 in fives.
    cards = [("Thermometer A", 15, 0, 25, 5, "15 degrees C"),
             ("Thermometer B", 40, 0, 50, 10, "40 degrees C"),
             ("Thermometer C", 25, 0, 100, 25, "25 degrees C")]

    def draw(sl):
        steps = []
        for index, (title, value, lo, hi, major, answer) in enumerate(cards):
            cx = 0.75 + index * 4.10
            V.thermo_card(sl, cx, 2.15, 3.70, 3.55, title, value, lo, hi, major,
                          label_size=13)
            steps.append(capture(sl, lambda cx=cx, answer=answer:
                                 V.answer_banner(sl, cx + 0.12, 5.85, 3.46,
                                                 answer, size=21, h=0.64)))
        return steps

    return built(
        prs, "We Do: Read Each One Together", "whiteboard", draw,
        [
            "SAY:",
            "- Three thermometers. We read them together, one at a time.",
            "- First job every time: what are the numbered marks going up in?",
            "- A goes up in fives. B goes up in tens. C goes up in twenty-fives.",
            "- Write your reading on your board. Do not forget the unit.",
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
            "C is the one that catches students - the same height of column on a",
            "different scale means a different reading. Ask why before revealing.",
            "",
            "WATCH FOR:",
            "- Students who read C as 25 because they counted one mark, not",
            "  because they used the scale. Ask them what one mark is worth.",
        ],
        prompt="Check the scale first. What are the numbered marks going up in?",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "4 C"), ("B", "18 C"), ("C", "38 C"), ("D", "95 C")]

    def draw(sl):
        for index, (letter, text) in enumerate(options):
            ox = 0.90 + index * 3.05
            V.panel(sl, ox, 2.35, 2.75, 1.15, fill=V.PALE_BLUE, line=BLUE,
                    line_w=1.25)
            textbox(sl, ox + 0.10, 2.42, 0.55, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            textbox(sl, ox + 0.10, 2.84, 2.55, 0.50, text, size=26, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.90 + 2 * 3.05 + 1.375, 2.92, 2.90, 1.30,
                        color=GREEN)]
                + V.answer_banner(sl, 0.90, 3.66, 11.55,
                                  "C - about 38 degrees C is a very hot day.",
                                  size=24, h=0.66))),
            capture(sl, lambda: V.benchmark_strip(
                sl, 0.90, 4.46, 11.55, 1.05,
                [("0 C", "ice"), ("10 C", "cold morning"),
                 ("20 C", "a room"), ("38 C", "a heatwave"),
                 ("100 C", "boiling water")], size=13, value_size=22)),
        ]

    return hinge(
        prs, "Which is a sensible temperature for a very hot day in Melbourne?",
        "Use the five temperatures you learned. Write A, B, C or D on your board.",
        draw,
        "Confusing hot air with boiling water",
        "Students who choose D know 100 degrees is hot, but that is water "
        "boiling, not air. No day anywhere on Earth has reached 95 degrees C.",
        [
            "SAY:",
            "- Four temperatures. Only one of them could be a hot Melbourne day.",
            "- Check each one against the five you learned.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "- Ask a student who chose C to say which benchmark they used.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the benchmarks that prove it.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        V.benchmark_strip(sl, 0.75, 2.30, 11.80, 1.70,
                          [("0 C", "water freezes"), ("10 C", "cold morning"),
                           ("20 C", "a comfortable room"),
                           ("37 C", "your body"), ("100 C", "water boils")],
                          size=15, value_size=30)
        textbox(sl, 0.75, 4.30, 11.80, 0.80,
                "Before you accept any reading, ask: which of these five is it "
                "closest to?", size=21, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)
        for index, (text, verdict, colour) in enumerate(
                (("A bath at 40 C", "sensible - warmer than your body", GREEN),
                 ("A bath at 4 C", "not sensible - that is nearly ice", RED),
                 ("A bath at 90 C", "not sensible - nearly boiling", RED))):
            cy = 5.15 + index * 0.62
            textbox(sl, 1.60, cy, 4.20, 0.46, text, size=19, bold=True,
                    color=BLACK)
            textbox(sl, 6.00, cy, 6.20, 0.46, verdict, size=19, bold=True,
                    color=colour)

    return reteach(
        prs, "Does This Reading Make Sense?",
        "Hold the five benchmarks in your head, then test each claim against them.",
        draw,
        [
            "SAY:",
            "- Here are the five again. Read them with me.",
            "- Now a bath at 40 degrees. Which benchmark is that near?",
            "- Just above your body at 37. So yes, that is a warm bath.",
            "- A bath at 4 degrees. That is nearly ice. Not sensible.",
            "- A bath at 90 degrees. Nearly boiling. Definitely not.",
            "",
            "DO:",
            "- Do the first one with the class, then the other two in pairs.",
            "- Ask for a thumbs up or down before you read each verdict.",
            "",
            "TEACHER NOTES:",
            "Pitched at the Level 2 floor: compare and order rather than read a",
            "scale. Every student can say hotter or colder than my body.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _you_do_worked(sl, px, py):
    # The panel gives 3.64 in of drawing room. The thermometer's bulb hangs
    # 0.67 in below its column, so the column itself has to stop well short.
    x, y, h = px + 0.52, py + 0.16, 1.80
    V.thermometer(sl, x, y, h, 0, 50, 10, value=20, unit=None, label_size=12)
    V.steps_strip(sl, px + 2.05, py + 0.20, 2.80,
                  ["Check the scale: tens.",
                   "Find the top of the column.",
                   "Read it, and write the unit."], size=13, h=0.50, gap=0.10)
    textbox(sl, px + 0.22, py + 2.76, 4.60, 0.46, "Answer: 20 degrees C",
            size=22, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 3.24, 4.60, 0.34,
            "Copy the thermometer, then write the reading.",
            size=13, color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    # Four different scales, none of them with more than six labelled marks -
    # any finer and the numbers collide at this height.
    readings = [(20, 0, 30, 10), (40, 0, 60, 20), (75, 0, 100, 25),
                (30, 0, 40, 10)]

    def mild(sl, x, y, w, h):
        made = []
        for index, (value, lo, hi, major) in enumerate(readings):
            cx = x + 0.42 + index * 1.62
            made.append(textbox(sl, cx - 0.52, y + 0.02, 1.55, 0.30,
                                "(%s)" % "abcd"[index], size=15, bold=True,
                                color=CHALK, align=PP_ALIGN.CENTER))
            made += [s for group in V.thermometer(
                sl, cx, y + 0.36, 1.05, lo, hi, major, value=value, w=0.34,
                unit=None, label_size=10).values() for s in group]
        return made

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) The marks go up in tens. The column stops on the "
                         "fourth mark. What is the temperature?",
                         "(f) Put these in order, coldest first: 12 C, 4 C, "
                         "31 C, 19 C.",
                         "(g) Ava writes 25 for the classroom. What has she "
                         "left off?"],
                        size=15, color=BLACK, space_after=6)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Reading the Scale",
        ["Check the scale", "Find the top of the column", "Write the unit"],
        "Worked example - set it out like this", _you_do_worked,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Read each thermometer",
             "draw": mild, "h": 2.72},
            {"tier": "warm", "label": "Part 2", "blurb": "Read, order and check",
             "draw": warm, "h": 2.10},
        ],
        "Copy each thermometer, then write the reading beside it.",
        [
            "SAY:",
            "- Your turn now, in your grid book.",
            "- Look at the worked example on the left. Copy that set-out.",
            "- Part 1 is reading. Part 2 asks you to think as well.",
            "- Everyone starts at Part 1.",
            "",
            "DO:",
            "- 10 minutes across both Your Turn slides.",
            "- Print the Enabling Scaffold for anyone who needs the scales drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) 20 degrees C, (b) 40 degrees C, (c) 75 degrees",
            "C, (d) 30 degrees C.",
            "Part 2 answers: (e) 40 degrees C. (f) 4, 12, 19, 31. (g) the unit -",
            "degrees C.",
            "",
            "WATCH FOR:",
            "- Students who read (b) and (c) as if the marks were tens. Ask them",
            "  what the numbered marks are going up in before they answer.",
        ],
    )


def _you_do_2_worked(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.36,
            "Match the range to the job.", size=15, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)
    for index, (label, scale, use) in enumerate(
            (("Fever", "35 to 42 C", "a person"),
             ("Room", "0 to 50 C", "the classroom"),
             ("Oven", "0 to 250 C", "baking"))):
        ty = py + 0.48 + index * 0.78
        V.panel(sl, px + 0.22, ty, 4.60, 0.68, fill=V.PALE_BLUE, line=BLUE,
                line_w=1.25)
        textbox(sl, px + 0.34, ty + 0.06, 1.35, 0.56, label, size=17, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        textbox(sl, px + 1.72, ty + 0.06, 1.55, 0.56, scale, size=17, bold=True,
                color=V.WARM, anchor=MSO_ANCHOR.MIDDLE,
                align=PP_ALIGN.CENTER)
        textbox(sl, px + 3.30, ty + 0.06, 1.45, 0.56, use, size=14, color=CHALK,
                anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 2.96, 4.60, 0.42,
            "Pick the scale your reading fits inside.", size=17, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(h) The classroom is 21 C and outside is 9 C. Which "
                         "is warmer, and by how much?",
                         "(i) A freezer is 18 C colder than freezing point. Is "
                         "it above or below 0 C?",
                         "(j) Name something you would measure with a 250 C "
                         "thermometer."],
                        size=15, color=BLACK, space_after=6)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(k) Jo checks a sick child with a thermometer that "
                         "reads 0 C to 250 C. Explain why that is a poor "
                         "choice.",
                         "(l) Design a scale for a fridge thermometer. Give the "
                         "lowest and highest numbers and what the marks go up "
                         "in. Justify it.",
                         "(m) Two thermometers each show a column half way up. "
                         "Can the readings differ? Explain."],
                        size=15, color=BLACK, space_after=6)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Choosing the Right Thermometer",
        ["Read the tip box", "Match the scale to the job", "Justify your choice"],
        "New move - choosing the scale", _you_do_2_worked,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Compare and choose",
             "draw": warm, "h": 2.20},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: choose and justify", "draw": spicy, "h": 2.62},
        ],
        "Write a full sentence for every question that asks you to explain.",
        [
            "SAY:",
            "- Move to this slide when you have finished Parts 1 and 2.",
            "- The tip box on the left teaches something new: choosing a scale.",
            "- A thermometer only works if your reading lands inside its range.",
            "- The Extension asks you to justify, not just answer.",
            "",
            "DO:",
            "- Point out the tip box before anyone starts the Extension.",
            "- Print the Extension sheet for students who want more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (h) the classroom, by 12 degrees C. (i) below 0 C.",
            "(j) an oven, or hot cooking oil.",
            "Extension answers: (k) a person sits near 37, so almost the whole",
            "scale is wasted and the marks are too far apart to read a fever.",
            "(l) about 0 C to 10 C, marks going up in 1 - a fridge only ever",
            "sits in a narrow range. (m) yes - half way up depends on the scale.",
            "",
            "WATCH FOR:",
            "- Students who answer (m) with yes but cannot say why. Push them",
            "  back to thermometer C in the We Do.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Temperature: Reading a Thermometer",
    header_notes=[
        "SAY:",
        "- This week is all about temperature.",
        "- Today we learn the unit, and how to read a thermometer.",
        "",
        "TEACHER NOTES:",
        "Term 3 Week 10, Session 1 of 3. Some of you may remember reading a",
        "measuring jug last week; if this feels new, that is okay.",
        "Every reading today lands on a numbered mark. Session 2 is the one that",
        "deals with readings between the marks - hold that back.",
        "Have a jug of cold water and a jug of warm water ready for the Launch.",
    ],
    review_focus="Mass: Whole and Part Units",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Reading mass on a kitchen scale.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Mass unit. Keep it brisk and low stakes -",
        "this is recall practice, not new teaching.",
        "It is also today's warm-up in disguise: same skill, round instrument.",
    ],
    reviews=[daily_review],
    fluency_focus="Short Division with Renaming",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: How Hot Is It, Exactly?",
    launch_materials="A jug of cold water, a jug of warm water, a thermometer",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your hands and your partner.",
        "",
        "DO:",
        "- Fill one jug with cold tap water and one with warm water before the",
        "  lesson. Not hot - warm.",
        "- Keep a real thermometer on the bench for the whole week if you have",
        "  one.",
    ],
    launch=launch,
    intention="We are learning to read a temperature in degrees Celsius from a "
              "thermometer.",
    criteria=["I can say that temperature is how hot or cold something is.",
              "I can read a thermometer when the column stops on a numbered "
              "mark.",
              "I can decide whether a temperature makes sense using what I "
              "know."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is a definition.",
        "The third is the reasoning one and it is what hinge 2 checks.",
    ],
    word_a="Temperature",
    word_b="Degrees Celsius",
    mini_a=mini_temperature,
    mini_b=mini_celsius,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_temperature,
    vocab_b=vocab_celsius,
    explore_title="Reading a Thermometer",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, then your grid book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the scales already drawn.",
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
    exit_questions=("A thermometer's numbered marks go up in tens. The column "
                    "stops level with the second mark above zero. What is the "
                    "temperature?",
                    "Sam says it was 60 degrees C outside today. Do you agree? "
                    "Explain."),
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
        "Answers: 20 degrees C. No - 60 degrees C is far hotter than the hottest",
        "day recorded in Melbourne; a very hot day is about 40 degrees C.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Sam have",
        "  not attached the benchmarks to anything real yet.",
    ],
    reflect_criteria=["I can say that temperature is how hot or cold something "
                      "is.",
                      "I can read a thermometer when the column stops on a "
                      "numbered mark.",
                      "I can decide whether a temperature makes sense."],
    reflect_question="Turn and talk: what is one temperature you will remember "
                     "forever, and why?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner one temperature you will remember.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: 0, 20, 37 or 100 with a reason attached.",
        "Tomorrow the column stops between the marks - that is the hard one.",
    ],
)
