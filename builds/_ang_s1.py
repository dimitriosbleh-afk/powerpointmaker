"""
Session 1 - Angles as Turns (Year 3/4, Term 4 Week 1).

Core descriptor: VC2M3M05 - identify angles as measures of turn.
Floor: VC2M2M05 - quarter, half, three-quarter and full measures of turn in
everyday situations. Ceiling: VC2M5M04 - a quarter turn is 90 degrees.

The whole session is built on one idea: an angle is an amount of turn, and the
length of the arms has nothing to do with how big it is. Both hinge questions
check exactly that.
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, add_shape, capture, clock_face, textbox,
)
import _ang_vis as V
import _w6as_vis as A
from _ang_common import (
    band_panel, built, hinge, reteach, review_slide, sub_practice_slide,
    sub_slide, vocab_card, you_do_slide,
)


# ======================================================================================
# Daily Review - addition and subtraction in your head
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Adding and Subtracting in Your Head",
        "Split each number into tens and ones. 47 + 38 becomes 40 + 30 = 70, then "
        "7 + 8 = 15, then 70 + 15 = 85.",
        [
            {"q": "46 + 37", "a": "83   (40 + 30 = 70, 6 + 7 = 13, 70 + 13 = 83)"},
            {"q": "58 + 26", "a": "84   (50 + 20 = 70, 8 + 6 = 14, 70 + 14 = 84)"},
            {"q": "74 - 30", "a": "44   (take the 3 tens off the 7 tens)"},
            {"q": "63 - 28", "a": "35   (28 + 2 = 30, 30 + 33 = 63, so 2 + 33 = 35)"},
        ],
        [
            "SAY:",
            "- Daily Review first. Whiteboards out.",
            "- Read the reminder at the top with me.",
            "- Number 1. Split both numbers, then put the parts back together.",
            "- Boards up when you have it.",
            "",
            "DO:",
            "- Give about 30 seconds per question, then reveal.",
            "- Take one student's method out loud before each reveal.",
            "",
            "CLICK 1 - the answer to 46 + 37.",
            "CLICK 2 - the answer to 58 + 26.",
            "CLICK 3 - the answer to 74 - 30.",
            "CLICK 4 - the answer to 63 - 28.",
            "",
            "TEACHER NOTES:",
            "Question 4 is the rearranging one - count on from 28 to 63 in easy",
            "steps. Accept any method a student can explain.",
            "",
            "WATCH FOR:",
            "- Students who add the tens then forget the ones. Point back at the",
            "  reminder line rather than reteaching the whole method.",
        ],
        question_size=30,
        answer_size=19,
    )


# ======================================================================================
# Number Fluency - subtraction, three digits, no renaming
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Three Digits, No Renaming"

FLUENCY_MODEL = dict(
    title="I Do: 758 - 324",
    icon_name="teacher",
    headers=["H", "T", "O"],
    top=["7", "5", "8"],
    bottom=["3", "2", "4"],
    steps=[
        {"ring": 2, "ans": (2, "4"),
         "text": "Ones first. 8 ones take away 4 ones leaves 4 ones."},
        {"ring": 1, "ans": (1, "3"),
         "text": "Now the tens. 5 tens take away 2 tens leaves 3 tens."},
        {"ring": 0, "ans": (0, "4"),
         "text": "Hundreds last. 7 hundreds take away 3 hundreds leaves 4 hundreds.",
         "flag": "Every top digit was big enough, so nothing was renamed."},
    ],
    answer="758 - 324 = 434",
    check="Check: 434 + 324 = 758.",
    note_lines=[
        "SAY:",
        "- Watch how I set this out. Hundreds, tens and ones, lined up.",
        "- I always start in the ones column, on the right.",
        "- 8 ones take away 4 ones. That leaves 4 ones.",
        "- Now the tens. Then the hundreds.",
        "",
        "DO:",
        "- Model writing it in your own book on the visualiser if you have one.",
        "- Point to the column heading each time you move left.",
        "",
        "CLICK 1 - the ones column.",
        "CLICK 2 - the tens column.",
        "CLICK 3 - the hundreds column, and why nothing was renamed.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "No renaming today - every top digit is bigger than the one below it.",
        "Name that out loud so tomorrow's renaming has something to contrast with.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 869 - 517",
    icon_name="whiteboard",
    headers=["H", "T", "O"],
    top=["8", "6", "9"],
    bottom=["5", "1", "7"],
    steps=[
        {"ring": 2, "ans": (2, "2"), "text": "9 ones take away 7 ones is 2 ones."},
        {"ring": 1, "ans": (1, "5"), "text": "6 tens take away 1 ten is 5 tens."},
        {"ring": 0, "ans": (0, "3"),
         "text": "8 hundreds take away 5 hundreds is 3 hundreds."},
    ],
    answer="869 - 517 = 352",
    check="Check: 352 + 517 = 869.",
    note_lines=[
        "SAY:",
        "- Your turn. Set it out on your whiteboard the same way I did.",
        "- Column headings first, then the two numbers lined up.",
        "- Start in the ones. Boards up when you have all three columns.",
        "",
        "DO:",
        "- 90 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - the ones column.",
        "CLICK 2 - the tens column.",
        "CLICK 3 - the hundreds column.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Digits that drift out of their columns. That is what causes the errors",
        "  once renaming starts tomorrow.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Subtraction Without Renaming",
    worked=dict(
        headers=["H", "T", "O"],
        top=["9", "8", "7"],
        bottom=["6", "5", "4"],
        answer=["3", "3", "3"],
        caption="987 - 654 = 333",
        hints=[
            "Ones first, then tens, then hundreds.",
            "Line every digit up under its column heading.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("68 - 35", "33"),
        ("476 - 132", "344"),
        ("594 - 271", "323"),
        ("837 - 415", "422"),
        ("968 - 236", "732"),
        ("745 - 623", "122"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books now. Six questions, each one a little harder.",
        "- Copy the set-out from the worked example on the left.",
        "- Number 1 is a warm-up with two digits. Everyone can start there.",
        "",
        "DO:",
        "- 6 to 8 minutes. Walk the room and check columns are lined up.",
        "- Reveal the answers one at a time at the end and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "None of these need renaming. That is deliberate - the set-out is the",
        "thing being practised today.",
    ],
    footer="Set out every one in columns. Ones first.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.door_swing(
                sl, 0.75, 2.30, 3.10, 2.30, 62, label="A door turns on its hinge.")),
            capture(sl, lambda: V.tap_handle(
                sl, 5.80, 3.55, 1.00, 90, label="A tap turns.")),
            capture(sl, lambda: (
                [s for group in clock_face(sl, 9.90, 3.55, 1.00, 3, 0,
                                           marks="fives").values() for s in group]
                + [textbox(sl, 8.50, 4.72, 2.80, 0.36,
                           "The hands on a clock turn.", size=15, bold=True,
                           color=CHALK, align=PP_ALIGN.CENTER)]
            )),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.60, 10.10,
                "How far something turns is called an ANGLE.", size=22, h=0.70)),
        ]

    return built(
        prs, "What Turns in This Room?", "turntalk", draw,
        [
            "SAY:",
            "- Have a look around the room. What can you find that turns?",
            "- Turn and tell your partner one thing.",
            "- Let's check three of them together.",
            "- A door does not slide. It swings around its hinge.",
            "",
            "DO:",
            "- Open the classroom door part way, then all the way, as you click.",
            "- Turn a tap or a dial if you have one on the bench.",
            "",
            "CLICK 1 - the door on its hinge.",
            "CLICK 2 - the tap handle.",
            "CLICK 3 - the hands on a clock.",
            "CLICK 4 - the word we are learning today.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember quarter and half turns from earlier years. If",
            "this feels new, that is okay - we build it together.",
            "Keep the door open at different amounts through the lesson so students",
            "can look back at a real turning object.",
        ],
        prompt="Look around. What can you find in this room that turns?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_angle(sl, cx, top, cw, ch):
    V.angle_figure(sl, cx - 0.80, top + ch * 0.72, 1.55, 8, 58)


def mini_turn(sl, cx, top, cw, ch):
    parts = V.turn_dial(sl, cx, top + ch * 0.48, 0.90, 0.25, start_label=False)
    return parts


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Angle. The orange part shows the turn between the two arms.",
    "- Turn. The red arrow shows the pointer swinging around the middle.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Have students trace the turn in the air with one finger.",
    "",
    "TEACHER NOTES:",
    "Keep both diagrams on screen while students say the words. The picture is",
    "doing the defining, not the label.",
]


def vocab_angle(prs):
    def example(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.70, y + 2.10, 1.85, 5, 62,
                       arm_labels=("arm", "arm"))
        textbox(sl, x + 0.30, y + 2.24, 1.20, 0.34, "vertex", size=14, bold=True,
                color=CHALK, align=PP_ALIGN.RIGHT)

    def nonexample(sl, x, y, w, h):
        for i in range(2):
            ly = y + 0.85 + i * 0.95
            line = sl.shapes.add_connector(1, Inches(x + 0.60), Inches(ly),
                                           Inches(x + 4.10), Inches(ly))
            line.line.color.rgb = V.ARM
            line.line.width = Pt(4.0)
        textbox(sl, x + 0.60, y + 1.98, 3.50, 0.40, "no vertex, no turn", size=15,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Angle",
        "An angle is the amount of turn between two arms that meet at a point.",
        ["The two arms meet at a point called the vertex.",
         "The orange part shows how far one arm has turned from the other."],
        ["These two lines never meet, so there is no point to turn around.",
         "No vertex means no angle."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An angle is the amount of turn between two arms that meet at a point.",
            "- The point where they meet has a name. It is the vertex.",
            "- Trace the orange part with your finger. That is the angle.",
            "- Now look at the non-example. Why is there no angle there?",
            "",
            "DO:",
            "- Choral read the word, then the definition.",
            "- Have students make an angle with two fingers and open it wider.",
            "",
            "TEACHER NOTES:",
            "Vertex is worth naming now - it is used every day this week.",
        ],
    )


def vocab_turn(prs):
    def example(sl, x, y, w, h):
        # Low enough that the dial's "start" label clears the panel heading.
        V.turn_dial(sl, x + 2.40, y + 1.36, 0.82, 0.25, label="a quarter turn")

    def nonexample(sl, x, y, w, h):
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x + 0.55, y + 0.75, 1.10, 0.75)
        box.fill.solid()
        box.fill.fore_color.rgb = V.PALE_BLUE
        box.line.color.rgb = V.BLUE
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, x + 1.80, y + 0.98, 1.40, 0.30)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = RED
        arrow.line.fill.background()
        ghost = add_shape(sl, MSO_SHAPE.RECTANGLE, x + 3.35, y + 0.75, 1.10, 0.75)
        ghost.fill.background()
        ghost.line.color.rgb = V.GREY
        textbox(sl, x + 0.55, y + 1.72, 3.90, 0.40, "this is a slide, not a turn",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Turn",
        "A turn is a movement around a fixed point. We name turns as a quarter, "
        "a half, three-quarters or a full turn.",
        ["The pointer stays joined at the middle and swings around.",
         "It has swung a quarter of the way around, so it is a quarter turn."],
        ["The box moves across without swinging around anything.",
         "Nothing turns, so there is no angle."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A turn is a movement around a fixed point.",
            "- Watch the pointer. It stays joined in the middle and swings around.",
            "- That is a quarter turn.",
            "- Now the non-example. The box slides across. Nothing swings.",
            "",
            "DO:",
            "- Stand up. Face the front. Make a quarter turn to your right.",
            "- Now a half turn. You should be facing the back wall.",
            "",
            "TEACHER NOTES:",
            "Doing the turn with their bodies is the Level 2 move and it makes the",
            "language stick. Do not skip it.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    cards = [("Quarter turn", 0.25, "a quarter of the way around"),
             ("Half turn", 0.5, "two quarter turns"),
             ("Three-quarter turn", 0.75, "three quarter turns"),
             ("Full turn", 1.0, "back where it started")]

    def draw(sl):
        steps = []
        for index, (title, fraction, caption) in enumerate(cards):
            steps.append(capture(sl, lambda index=index, title=title,
                                 fraction=fraction, caption=caption: V.turn_card(
                sl, 0.72 + index * 3.05, 2.05, 2.85, 3.35, title, fraction,
                caption=caption)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.66, 10.10,
            "An angle is how far something has turned.", size=22, h=0.70)))
        return steps

    return built(
        prs, "An Angle is an Amount of Turn", "teacher", draw,
        [
            "SAY:",
            "- Watch the pointer. It starts pointing straight up every time.",
            "- A quarter turn. It has gone a quarter of the way around.",
            "- Keep going. A half turn is two quarter turns.",
            "- Three-quarters. And a full turn brings it back to the start.",
            "",
            "DO:",
            "- Point at the grey start line on each card before you click.",
            "- Have the class make each turn standing up as it appears.",
            "",
            "CLICK 1 - the quarter turn.",
            "CLICK 2 - the half turn.",
            "CLICK 3 - the three-quarter turn.",
            "CLICK 4 - the full turn.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Grey line is where the pointer started. Red line is where it finished.",
            "The red band is the turn itself - that is the angle.",
        ],
        prompt="The pointer starts straight up. Watch how far it swings each time.",
    )


def i_do_2(prs):
    def draw(sl):
        steps = [
            capture(sl, lambda: (
                V.angle_shapes(V.angle_figure(sl, 1.85, 4.30, 0.95, 8, 52))
                + [textbox(sl, 1.05, 4.70, 2.60, 0.40, "Angle A", size=20,
                           bold=True, color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: (
                V.angle_shapes(V.angle_figure(sl, 5.10, 4.30, 1.85, 8, 52))
                + [textbox(sl, 4.70, 4.70, 2.60, 0.40, "Angle B", size=20,
                           bold=True, color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: V.rule_banner(
                sl, 7.90, 2.10, 4.90,
                "Ben says B is bigger because its arms are longer.", size=17,
                h=0.86, colour=V.BLUE)),
            capture(sl, lambda: (
                V.angle_shapes(V.angle_figure(sl, 9.10, 4.90, 1.70, 8, 52,
                                              fill=V.PALE_BLUE))
                + V.angle_shapes(V.angle_figure(sl, 9.10, 4.90, 0.90, 8, 52,
                                                shade=False, arm_color=RED,
                                                arm_width=3.0, arc=False))
                + [textbox(sl, 7.90, 5.98, 4.90, 0.40,
                           "A laid on top of B - the same opening", size=16,
                           bold=True, color=RED, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: V.answer_banner(
                sl, 0.70, 6.10, 6.60, "Angle A and Angle B are the same size.",
                size=22, h=0.70)),
        ]
        return steps

    return built(
        prs, "Long Arms, Short Arms - the Same Turn", "teacher", draw,
        [
            "SAY:",
            "- Here is Angle A. Small arms.",
            "- Here is Angle B. Much longer arms.",
            "- Ben in another class says B must be bigger. What do you think?",
            "- Watch. I am putting A on top of B. Look at the opening.",
            "- The arms are different lengths but the turn is exactly the same.",
            "",
            "DO:",
            "- Take two or three student opinions before you click 4.",
            "- Model it with two rulers and two pencils held at the same opening.",
            "",
            "CLICK 1 - Angle A.",
            "CLICK 2 - Angle B.",
            "CLICK 3 - Ben's claim.",
            "CLICK 4 - A laid on top of B.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "This is the misconception the whole unit trips on. Come back to it",
            "every time a student says an angle looks bigger.",
        ],
        prompt="Which angle is bigger, A or B? Think before you answer.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", 0.25), ("B", 0.5), ("C", 0.75), ("D", 1.0)]

    def draw(sl):
        for index, (letter, fraction) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.05, 2.65, 2.20, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.10, 2.10, 0.60, 0.42, letter, size=22, bold=True,
                    color=V.BLUE)
            V.turn_dial(sl, x + 1.36, 3.24, 0.78, fraction, start_label=False)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2.85 + 1.325, 3.15, 2.75, 2.32, color=GREEN)]
                + V.answer_banner(sl, 0.80, 4.42, 5.55, "B is the half turn.",
                                  size=22, h=0.66))),
            capture(sl, lambda: (
                [textbox(sl, 6.85, 4.30, 5.85, 0.32,
                         "A half turn is two quarter turns:", size=16, bold=True,
                         color=CHALK)]
                + V.angle_shapes(V.angle_figure(sl, 7.45, 5.14, 0.46, 0, 90,
                                                arc=False))
                + [textbox(sl, 8.05, 4.88, 0.46, 0.44, "+", size=22, bold=True,
                           color=CHALK, align=PP_ALIGN.CENTER,
                           anchor=MSO_ANCHOR.MIDDLE)]
                + V.angle_shapes(V.angle_figure(sl, 9.15, 5.14, 0.46, 0, 90,
                                                arc=False))
                + [textbox(sl, 9.75, 4.88, 0.46, 0.44, "=", size=22, bold=True,
                           color=CHALK, align=PP_ALIGN.CENTER,
                           anchor=MSO_ANCHOR.MIDDLE)]
                + V.angle_shapes(V.angle_figure(sl, 10.85, 5.14, 0.46, 0, 180,
                                                arc=False)))),
        ]

    return hinge(
        prs, "Which dial shows a HALF turn?",
        "Grey line is the start. Red line is the finish. Show me A, B, C or D.",
        draw,
        "Counting the red band instead of the turn",
        "Students who choose C are looking at how much red they can see rather "
        "than where the pointer finished. Send them back to the finish line: a "
        "half turn ends pointing the opposite way to the start.",
        [
            "SAY:",
            "- Look at each dial. Grey is where the pointer started.",
            "- Which one has turned exactly half way around?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - why: a half turn is two quarter turns.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        for index, (title, fraction, caption) in enumerate(
                [("Quarter turn", 0.25, "one quarter of the way"),
                 ("Half turn", 0.5, "facing the opposite way"),
                 ("Three-quarter turn", 0.75, "three quarters of the way"),
                 ("Full turn", 1.0, "right back to the start")]):
            V.turn_card(sl, 0.72 + index * 3.05, 2.20, 2.85, 3.25, title, fraction,
                        caption=caption)
        textbox(sl, 0.72, 5.62, 11.90, 0.90,
                ["Point at the RED line. That is where the pointer finished.",
                 "Half turn: the pointer is facing the opposite way to the start."],
                size=19, color=BLACK, space_after=6)

    return reteach(
        prs, "Naming a Turn",
        "Look at the finish line, not how much red you can see.",
        draw,
        [
            "SAY:",
            "- Let's slow this right down. All four turns are here together.",
            "- Put your finger on the grey line. That is the start, every time.",
            "- Now find the red line. That is where it finished.",
            "- Half turn: the pointer ends up facing the opposite way.",
            "",
            "DO:",
            "- Stand up. Face the front, that is grey. Make each turn as I name it.",
            "- Do half turn twice - it is the one they lose.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        clock = clock_face(sl, 2.90, 4.10, 1.35, 12, 0, marks="fives")
        textbox(sl, 1.15, 5.86, 3.50, 0.40, "The hand starts at 12.", size=17,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                V.turn_arrow(sl, 2.90, 4.10, 1.10, 90, 90, clockwise=True)
                + [textbox(sl, 5.10, 2.10, 7.50, 0.50,
                           "12 round to 3: a quarter turn clockwise.",
                           size=21, color=BLACK)])),
            capture(sl, lambda: [textbox(
                sl, 5.10, 2.86, 7.50, 0.50,
                "12 round to 6: that is two quarters, so a half turn.", size=21,
                color=BLACK)]),
            capture(sl, lambda: [textbox(
                sl, 5.10, 3.62, 7.50, 0.50,
                "12 round to 9: three quarters of the way around.", size=21,
                color=BLACK)]),
            capture(sl, lambda: [textbox(
                sl, 5.10, 4.38, 7.50, 0.50,
                "12 all the way back to 12: a full turn.", size=21, color=BLACK)]),
            capture(sl, lambda: V.answer_banner(
                sl, 5.10, 5.20, 7.50,
                "A quarter turn moves the hand three numbers.", size=21, h=0.68)),
        ]

    return built(
        prs, "We Do: Turns on a Clock Face", "choral", draw,
        [
            "SAY:",
            "- The hand starts at 12 every time. Watch it turn clockwise.",
            "- 12 round to 3. How much of a turn is that? Say it with me.",
            "- 12 round to 6. Two quarters. What do we call that?",
            "- 12 round to 9. And all the way back to 12.",
            "",
            "DO:",
            "- Choral response for each one before you click.",
            "- Use the real classroom clock as well if you have one.",
            "",
            "CLICK 1 - the quarter turn to 3.",
            "CLICK 2 - the half turn to 6.",
            "CLICK 3 - the three-quarter turn to 9.",
            "CLICK 4 - the full turn back to 12.",
            "CLICK 5 - the pattern.",
            "",
            "TEACHER NOTES:",
            "Clockwise means the way clock hands go. Say the word every time; it is",
            "needed again in Session 4.",
        ],
        prompt="The hand starts at 12. How much has it turned each time?",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        V.panel(sl, 1.30, 2.05, 4.60, 2.20, fill=V.PALE_BLUE, line=V.BLUE)
        textbox(sl, 1.42, 2.10, 0.60, 0.42, "A", size=22, bold=True, color=V.BLUE)
        V.angle_figure(sl, 2.35, 3.85, 0.72, 10, 70)

        V.panel(sl, 6.60, 2.05, 4.60, 2.20, fill=V.PALE_BLUE, line=V.BLUE)
        textbox(sl, 6.72, 2.10, 0.60, 0.42, "B", size=22, bold=True, color=V.BLUE)
        V.angle_figure(sl, 7.65, 3.85, 1.55, 10, 70)

        return [
            capture(sl, lambda: V.answer_banner(
                sl, 1.30, 4.40, 9.90, "They are the same size.", size=24, h=0.66)),
            capture(sl, lambda: (
                V.angle_shapes(V.angle_figure(sl, 2.35, 3.85, 1.55, 10, 70,
                                              shade=False, arm_color=RED,
                                              arm_width=2.5, arc=False, dot=False))
                + [textbox(sl, 2.20, 2.12, 3.52, 0.40,
                           "A's arms stretched out - same opening",
                           size=14, bold=True, color=RED, align=PP_ALIGN.RIGHT)])),
        ]

    return hinge(
        prs, "Which angle is bigger, A or B?",
        "Write A, B or SAME on your whiteboard.",
        draw,
        "Longer arms look like a bigger angle",
        "Students who choose B are measuring the arms, not the turn. Stretching "
        "A's arms out to match B shows the opening never changed. Ask them where "
        "the turn actually is - it is at the vertex, not out at the ends.",
        [
            "SAY:",
            "- Two angles. A has short arms, B has long arms.",
            "- Which one is bigger? Or are they the same?",
            "- Write A, B or the word SAME. Boards up.",
            "",
            "DO:",
            "- Do not tell them the answer while you scan. Just count the boards.",
            "",
            "CLICK 1 - the answer.",
            "CLICK 2 - A's arms stretched out to match B.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more saying SAME - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        for index, (label, radius) in enumerate((("short arms", 0.70),
                                                 ("longer arms", 1.15),
                                                 ("longest arms", 1.60))):
            x = 1.60 + index * 3.60
            V.angle_figure(sl, x, 4.55, radius, 10, 60)
            textbox(sl, x - 1.40, 5.30, 2.80, 0.40, label, size=17, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.90, 11.60, 0.90,
                ["All three angles have the same opening at the vertex.",
                 "Put your finger on the vertex. That is where the angle lives."],
                size=19, color=BLACK, space_after=6)

    return reteach(
        prs, "The Angle Lives at the Vertex",
        "Making the arms longer does not change the turn.",
        draw,
        [
            "SAY:",
            "- Same angle three times. Only the arms have changed.",
            "- Put your finger on the vertex of the first one. Now the second.",
            "- The opening at the vertex is the same every time.",
            "",
            "DO:",
            "- Hand out two strips of card joined with a split pin if you have",
            "  them. Open them to a set angle, then slide the strips longer.",
            "- Ask: did the turn change? No. Only the arms.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _you_do_worked(sl, px, py):
    V.turn_dial(sl, px + 1.35, py + 1.58, 0.92, 0.75, start_label=True)
    textbox(sl, px + 2.50, py + 0.96, 2.40, 1.70,
            ["Step 1: find the grey start line.",
             "Step 2: follow the red arrow round.",
             "Step 3: it stopped three quarters of the way."],
            size=14, color=BLACK, space_after=6)
    textbox(sl, px + 0.22, py + 2.76, 4.60, 0.46,
            "Answer: a three-quarter turn", size=21, bold=True, color=GREEN,
            align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 3.24, 4.60, 0.40,
            "Copy the dial, then write the name underneath.",
            size=14, color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        made = []
        for index, fraction in enumerate((0.25, 0.5, 1.0, 0.75)):
            made += V.turn_dial(sl, x + 0.85 + index * 1.62, y + 0.72, 0.58,
                                fraction, start_label=False)["face"]
            made += [textbox(sl, x + 0.10 + index * 1.62, y + 1.42, 1.50, 0.32,
                             "(%s)" % "abcd"[index], size=15, bold=True,
                             color=CHALK, align=PP_ALIGN.CENTER)]
        return made

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(a) Draw a dial and show a quarter turn clockwise.",
                         "(b) Draw a dial and show a half turn.",
                         "(c) The minute hand goes from 12 to 6. Name the turn.",
                         "(d) You face the front, then face the back. Name the turn."],
                        size=17, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Naming and Drawing Turns",
        ["Copy the dial", "Follow the red arrow", "Write the name"],
        "Worked example - set it out like this", _you_do_worked,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Name the turn shown",
             "draw": mild, },
            {"tier": "warm", "label": "Part 2", "blurb": "Draw it, then name it",
             "lines": None, "draw": warm, },
        ],
        "Copy each dial, then write the name underneath.",
        [
            "SAY:",
            "- Your turn now, in your grid book.",
            "- Look at the worked example on the left. Copy that set-out.",
            "- Part 1 is naming. Part 2 asks you to draw the turn first.",
            "- Everyone starts at Part 1.",
            "",
            "DO:",
            "- 10 minutes across both Your Turn slides.",
            "- Print the Enabling Scaffold for anyone who needs the dials drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) quarter turn, (b) half turn, (c) full turn,",
            "(d) three-quarter turn.",
            "Part 2 answers: (c) half turn, (d) half turn.",
            "",
            "WATCH FOR:",
            "- Students who draw the arrow but not the finish line. The finish",
            "  line is what names the turn.",
        ],
    )


def _you_do_2_worked(sl, px, py):
    textbox(sl, px + 0.22, py + 0.10, 4.60, 0.90,
            "A quarter turn is a right angle. In degrees, a quarter turn is 90.",
            size=16, bold=True, color=CHALK)
    V.degree_strip(sl, px + 0.30, py + 1.05, 4.45,
                   [("quarter", "90", V.BLUE), ("half", "180", V.PURPLE),
                    ("3 quarters", "270", V.SECTOR_EDGE),
                    ("full", "360", GREEN)], h=0.56, size=13)
    textbox(sl, px + 0.22, py + 2.02, 4.60, 0.86,
            ["Each quarter turn adds another 90 degrees.",
             "90, then 180, then 270, then 360."],
            size=15, color=BLACK, space_after=4)
    textbox(sl, px + 0.22, py + 2.96, 4.60, 0.46, "Half turn = 180 degrees",
            size=21, bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) A robot faces north and makes two quarter turns "
                         "clockwise. Which way is it facing now?",
                         "(f) A tap opens with a half turn. How many quarter "
                         "turns is that?",
                         "(g) Draw the turn from 3 o'clock round to 9 o'clock, "
                         "then name it."],
                        size=17, color=BLACK, space_after=5)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(h) A quarter turn is 90 degrees. How many degrees is "
                         "a three-quarter turn? Show your working.",
                         "(i) A skater does a half turn, then a quarter turn the "
                         "same way. Name that whole turn and give its degrees.",
                         "(j) Is a full turn the same as no turn at all? Explain "
                         "in two sentences."],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Turns in Degrees",
        ["Read the tip box", "Count in quarter turns", "Write the degrees"],
        "New move - turns measured in degrees", _you_do_2_worked,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Turns in a real setting",
             "draw": warm, },
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: turns measured in degrees", "draw": spicy,
             },
        ],
        "Show your working for the degree questions.",
        [
            "SAY:",
            "- Move to this slide when you have finished Parts 1 and 2.",
            "- The tip box on the left teaches something new: degrees.",
            "- A quarter turn is 90 degrees. Every quarter turn adds another 90.",
            "- The Extension asks you to explain, not just answer.",
            "",
            "DO:",
            "- Point out the tip box before anyone starts the Extension.",
            "- Print the Extension sheet for students who want more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (e) south, (f) two quarter turns,",
            "(g) a half turn.",
            "Extension answers: (h) 270 degrees, three lots of 90.",
            "(i) three-quarter turn, 270 degrees.",
            "(j) You end up facing the same way, but you did turn - the turn is",
            "360 degrees, not 0.",
            "",
            "WATCH FOR:",
            "- Students who write 180 for a three-quarter turn. They counted the",
            "  quarters as two, not three.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Angles: Angles as Turns",
    header_notes=[
        "SAY:",
        "- This week is all about angles.",
        "- Today we learn what an angle actually is: an amount of turn.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 1, Session 1 of 4. Some of you may remember quarter and half",
        "turns from earlier years; if this feels new, that is okay.",
        "This session lays the foundation for the whole week. If students leave",
        "thinking an angle is about the length of the arms, Sessions 2 and 3 will",
        "not land.",
        "Have the classroom door free to swing, and a tap or dial on the bench.",
    ],
    review_focus="Adding and Subtracting in Your Head",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Adding and subtracting in your head.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk and low stakes - this is recall practice,",
        "not new teaching.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: What Turns in This Room?",
    launch_materials="The classroom door, a tap or dial, a clock, a spinner",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your partner.",
        "",
        "DO:",
        "- Make sure the classroom door can swing freely before the lesson.",
        "- Have a tap, a dial or a spinner on the front bench.",
    ],
    launch=launch,
    intention="We are learning to describe an angle as an amount of turn.",
    criteria=["I can show a quarter turn and a half turn with my arm.",
              "I can name a turn as a quarter, half, three-quarter or full turn.",
              "I can explain that the angle is the turn, not the length of the "
              "arms."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is a body movement.",
        "The third is the reasoning one and it is what both hinge questions check.",
    ],
    word_a="Angle",
    word_b="Turn",
    mini_a=mini_angle,
    mini_b=mini_turn,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_angle,
    vocab_b=vocab_turn,
    explore_title="Angles as Turns",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, then your grid book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the dials already drawn. Click the link to open it.",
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
    exit_questions=("You face the front, then turn to face the back wall. "
                    "Name the turn you made.",
                    "Mia says a big angle must have long arms. Is she right? "
                    "Explain."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=19,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. Each one needs a reason as well as an answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: a half turn. Mia is not right - the arms can be any length, the",
        "angle is the turn at the vertex.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Mia need the",
        "  re-teach on arm length again at the start of Session 2.",
    ],
    reflect_criteria=["I can show a quarter turn and a half turn with my arm.",
                      "I can name a turn as a quarter, half, three-quarter or full "
                      "turn.",
                      "I can explain that the angle is the turn, not the arms."],
    reflect_question="Turn and talk: where exactly does an angle live?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner where an angle lives.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: at the vertex, where the two arms meet.",
        "Tomorrow we meet the right angle - the one turn we measure everything",
        "else against.",
    ],
)
