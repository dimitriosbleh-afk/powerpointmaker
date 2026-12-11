"""
Session 4 - Angles All Around Us: Review and Apply (Year 3/4, Term 4 Week 1).

The last session of the week is not new content. The explicit teaching revisits
the two moves students wobbled on - turn language linked to angle names, and
estimating with a justification - and the core activity is application: worded
problems and open-ended tasks where students choose which of the week's
strategies to use.

Floor: VC2M2M05 - quarter, half and full turns in everyday situations.
Core: VC2M3M05 and VC2M4M04 - compare to a right angle, then name.
Ceiling: VC2M5M04 - construct and measure in degrees, and justify.
"""

from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, capture, clock_face, textbox,
)
import _ang_vis as V
import _cap_vis as C
from _ang_common import (
    built, hinge, reteach, review_slide, vocab_card, you_do_slide,
)


# ======================================================================================
# Daily Review - estimating capacity from familiar items
# ======================================================================================

def _can(sl, x, y, w, h):
    C.bottle(sl, x + w / 2.0 - 0.42, y + 0.35, 0.84, h - 0.80, label=None)


def _teapot(sl, x, y, w, h):
    C.jug(sl, x + w / 2.0 - 0.62, y + 0.30, 1.24, h - 0.85, 1000, 500,
          minor=0, level=900, labels=False, handle=True)


def _bathtub(sl, x, y, w, h):
    C.bucket(sl, x + w / 2.0 - 0.85, y + 0.40, 1.70, h - 0.95)


def _spoonful(sl, x, y, w, h):
    C.spoon(sl, x + w / 2.0, y + h * 0.45, 1.60)


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Estimating Capacity",
        "Use something you know to help you. A milk carton is 1 L. A teaspoon is "
        "about 5 mL.",
        [
            {"q": "A can of drink holds about...", "a": "375 mL", "draw": _can},
            {"q": "A kettle holds about...", "a": "1.5 L", "draw": _teapot},
            {"q": "A mop bucket holds about...", "a": "10 L", "draw": _bathtub},
            {"q": "A spoon of cough syrup is about...", "a": "5 mL",
             "draw": _spoonful},
        ],
        [
            "SAY:",
            "- Daily Review. Estimating, not measuring.",
            "- Think of something you already know the size of, then compare.",
            "- A milk carton is 1 litre. A teaspoon is about 5 millilitres.",
            "- Write your estimate with the unit on your board.",
            "",
            "DO:",
            "- Accept any estimate in the right ballpark, then reveal.",
            "- Ask what the student compared it to before each reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "The reasoning matters more than the number. A can is a bit more than",
            "a third of a litre; a kettle is one and a half milk cartons.",
            "",
            "WATCH FOR:",
            "- Estimates with no unit. Push for the unit every time.",
        ],
        question_size=16,
        answer_size=22,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, four digits, with renaming
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Four Digits with Renaming"

FLUENCY_MODEL = dict(
    title="I Do: 6473 - 2158",
    icon_name="teacher",
    headers=["Th", "H", "T", "O"],
    top=["6", "4", "7", "3"],
    bottom=["2", "1", "5", "8"],
    steps=[
        {"ring": 3, "above": {2: "6", 3: "13"}, "strike": [2, 3],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "Ones: 3 take away 8 is not enough. Rename 1 ten, so we have "
                 "6 tens and 13 ones."},
        {"ans": (3, "5"), "text": "13 ones take away 8 ones leaves 5 ones."},
        {"ring": 2, "ans": (2, "1"),
         "text": "Tens: 6 tens take away 5 tens leaves 1 ten."},
        {"ring": 1, "ans": (1, "3"),
         "text": "Hundreds: 4 take away 1 leaves 3 hundreds."},
        {"ring": 0, "ans": (0, "4"),
         "text": "Thousands: 6 take away 2 leaves 4 thousands."},
    ],
    answer="6473 - 2158 = 4315",
    check="Check: 4315 + 2158 = 6473.",
    note_lines=[
        "SAY:",
        "- Four columns and a rename. Everything we have practised this week.",
        "- Start in the ones. 3 take away 8. Not enough.",
        "- Rename 1 ten as 10 ones. 7 tens becomes 6 tens. Ones becomes 13.",
        "- Now work left. Tens, hundreds, thousands.",
        "",
        "DO:",
        "- Cross out the 7 and the 3 as you say the rename out loud.",
        "",
        "CLICK 1 - the rename in the ones column.",
        "CLICK 2 - the ones answer.",
        "CLICK 3 - the tens column.",
        "CLICK 4 - the hundreds column.",
        "CLICK 5 - the thousands column.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Only the ones column needs renaming here. That is deliberate - the new",
        "thing today is the fourth column, not extra renames.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 8674 - 2539",
    icon_name="whiteboard",
    headers=["Th", "H", "T", "O"],
    top=["8", "6", "7", "4"],
    bottom=["2", "5", "3", "9"],
    steps=[
        {"ring": 3, "above": {2: "6", 3: "14"}, "strike": [2, 3],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "Ones: 4 take away 9 is not enough. Rename 1 ten, so we have "
                 "6 tens and 14 ones."},
        {"ans": (3, "5"), "text": "14 ones take away 9 ones leaves 5 ones."},
        {"ring": 2, "ans": (2, "3"),
         "text": "Tens: 6 tens take away 3 tens leaves 3 tens."},
        {"ring": 1, "ans": (1, "1"),
         "text": "Hundreds: 6 take away 5 leaves 1 hundred."},
        {"ring": 0, "ans": (0, "6"),
         "text": "Thousands: 8 take away 2 leaves 6 thousands."},
    ],
    answer="8674 - 2539 = 6135",
    check="Check: 6135 + 2539 = 8674.",
    note_lines=[
        "SAY:",
        "- Your turn. Four columns on your whiteboard.",
        "- Check the ones column first. Do you need to rename?",
        "- Show your crossing out. Boards up when you have all four columns.",
        "",
        "DO:",
        "- 2 minutes. Look for the crossed-out ten on every board.",
        "",
        "CLICK 1 - the rename in the ones column.",
        "CLICK 2 - the ones answer.",
        "CLICK 3 - the tens column.",
        "CLICK 4 - the hundreds column.",
        "CLICK 5 - the thousands column.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards showing 6145. The tens column was worked out before the rename",
        "  was taken off it.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Renaming with Four Digits",
    worked=dict(
        headers=["Th", "H", "T", "O"],
        top=["5", "4", "6", "2"],
        bottom=["2", "3", "1", "8"],
        answer=["3", "1", "4", "4"],
        above={2: "5", 3: "12"},
        strikes=(2, 3),
        caption="5462 - 2318 = 3144",
        hints=[
            "Ones first. If the top digit is too small, rename.",
            "1 ten becomes 10 ones. Cross out and write the new digits.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("63 - 28", "35"),
        ("452 - 127", "325"),
        ("3846 - 1219", "2627"),
        ("5231 - 2814", "2417"),
        ("7402 - 3568", "3834"),
        ("6015 - 2749", "3266"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Number 1 is a two-digit warm-up. Everyone can start there.",
        "- Numbers 5 and 6 have a zero in the way. Take those slowly.",
        "",
        "DO:",
        "- 8 to 10 minutes. Walk the room looking for crossed-out digits.",
        "- Reveal the answers one at a time and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "In 7402 - 3568 and 6015 - 2749 the column to the left is a zero, so the",
        "rename has to come from two columns over. Model one on the board if",
        "several students stall.",
    ],
    footer="Show your renaming, not just the answer.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.door_swing(sl, 0.90, 2.30, 3.10, 2.05, 90)
                + [textbox(sl, 0.70, 4.52, 3.50, 0.40,
                           "a door opened to here", size=16, bold=True,
                           color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: (
                [s for group in clock_face(sl, 6.65, 3.35, 1.05, 12, 10,
                                           marks="fives").values() for s in group]
                + [textbox(sl, 4.90, 4.52, 3.50, 0.40,
                           "the hands at ten past twelve", size=16, bold=True,
                           color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: (
                V.door_swing(sl, 9.20, 2.30, 3.10, 2.05, 140)
                + [textbox(sl, 9.00, 4.52, 3.50, 0.40,
                           "the same door opened further", size=16, bold=True,
                           color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.30, 10.10,
                "Right angle. Acute. Obtuse. You know all three.", size=22,
                h=0.70)),
        ]

    return built(
        prs, "Angles All Around Us", "choral", draw,
        [
            "SAY:",
            "- Three angles from real life. Name each one out loud with me.",
            "- The door opened to here. What is that angle called?",
            "- The clock hands at ten past twelve. Bigger or smaller than a",
            "  right angle?",
            "- The same door pushed further open. Now what is it?",
            "",
            "DO:",
            "- Choral response for each one before you click.",
            "- Use the real door and the real clock in the room.",
            "",
            "CLICK 1 - the door at a right angle.",
            "CLICK 2 - the clock hands.",
            "CLICK 3 - the door opened further.",
            "CLICK 4 - the three names you already know.",
            "",
            "TEACHER NOTES:",
            "This is a warm recall of the whole week, not new content. Keep it",
            "quick - two minutes at most.",
        ],
        prompt="Name each of these angles out loud.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_estimate(sl, cx, top, cw, ch):
    V.angle_figure(sl, cx - 0.70, top + ch * 0.74, 1.40, 12, 118)
    textbox(sl, cx - 0.30, top + ch * 0.24, 1.90, 0.36, "about 120?", size=15,
            bold=True, color=V.SECTOR_EDGE)


def mini_revolution(sl, cx, top, cw, ch):
    V.turn_dial(sl, cx, top + ch * 0.48, 0.88, 1.0, start_label=False)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words to finish the week. Read them with me.",
    "- Estimate. A sensible close guess, worked out by comparing.",
    "- Revolution. A full turn, right back where it started.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Spin one finger through a full revolution.",
    "",
    "TEACHER NOTES:",
    "Estimate is the word the Level 4 descriptor uses. It is not guessing - it",
    "is comparing to something you already know.",
]


def vocab_estimate(prs):
    def example(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.85, y + 2.20, 1.75, 10, 122)
        V.tester_on_angle(sl, x + 0.85, y + 2.20, 1.75, 10, 122, tester=1.10)
        textbox(sl, x + 0.30, y + 2.36, 4.60, 0.36,
                "bigger than 90, not near 180 - so about 120", size=15, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.85, y + 2.20, 1.75, 10, 122)
        textbox(sl, x + 0.30, y + 2.36, 4.60, 0.36,
                "\"about 400\" - nothing was compared", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Estimate",
        "To estimate is to work out a sensible close answer by comparing to "
        "something you already know.",
        ["The tester shows it is past a right angle but nowhere near straight.",
         "So a sensible estimate is about 120 degrees."],
        ["A number picked out of the air is a guess, not an estimate.",
         "A full turn is only 360, so 400 was never possible."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- To estimate is to work out a close answer by comparing.",
            "- Look at the example. What do we compare it to? A right angle.",
            "- Bigger than 90, but nowhere near a straight line. So about 120.",
            "- The non-example is just a number. Nothing was compared.",
            "",
            "DO:",
            "- Ask two students to estimate the angle of the open door and say",
            "  what they compared it to.",
            "",
            "TEACHER NOTES:",
            "The reasoning is the skill, not the number. Always ask what did you",
            "compare it to.",
        ],
    )


def vocab_revolution(prs):
    def example(sl, x, y, w, h):
        # Low enough that the dial's "start" label clears the panel heading.
        V.turn_dial(sl, x + 2.55, y + 1.36, 0.82, 1.0, label="a full turn")

    def nonexample(sl, x, y, w, h):
        V.turn_dial(sl, x + 2.55, y + 1.36, 0.82, 0.5, label="only a half turn")

    return vocab_card(
        prs, "Revolution",
        "A revolution is one full turn, all the way around and back to the "
        "start. It is 360 degrees.",
        ["The pointer has gone all the way around.",
         "It finishes facing exactly where it started."],
        ["This pointer has only gone half way around.",
         "That is a straight angle, not a revolution."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A revolution is one full turn.",
            "- Watch the arrow. All the way around, back to the start.",
            "- The non-example only went half way. What do we call that one?",
            "",
            "DO:",
            "- Stand up and make one full revolution on the spot.",
            "- Then a half turn, and ask for its name.",
            "",
            "TEACHER NOTES:",
            "A revolution finishes where it started, but a turn still happened.",
            "That idea comes back in the Extension.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    rows = [("a quarter turn", "a right angle", "90 degrees", 0.25, 0, 90),
            ("a half turn", "a straight angle", "180 degrees", 0.5, 0, 180),
            ("a full turn", "a revolution", "360 degrees", 1.0, 90, 359)]

    def draw(sl):
        steps = []
        for index, (turn, name, deg, fraction, base, size) in enumerate(rows):
            y = 2.10 + index * 1.34

            def one(y=y, turn=turn, name=name, deg=deg, fraction=fraction,
                    base=base, size=size):
                made = V.turn_dial(sl, 1.90, y + 0.60, 0.54, fraction,
                                   start_label=False)
                shapes = (made["face"] + made["start"] + made["arrow"]
                          + made["finish"])
                shapes.append(textbox(sl, 2.70, y + 0.10, 2.90, 1.00, turn,
                                      size=21, bold=True, color=CHALK,
                                      anchor=MSO_ANCHOR.MIDDLE))
                shapes.append(textbox(sl, 5.65, y + 0.10, 0.60, 1.00, "=",
                                      size=24, bold=True, color=RED,
                                      align=PP_ALIGN.CENTER,
                                      anchor=MSO_ANCHOR.MIDDLE))
                shapes += V.angle_shapes(V.angle_figure(
                    sl, 6.70, y + 1.05, 0.85, base, size,
                    square=(size == 90)))
                shapes.append(textbox(sl, 8.00, y + 0.10, 2.90, 1.00, name,
                                      size=21, bold=True, color=CHALK,
                                      anchor=MSO_ANCHOR.MIDDLE))
                shapes.append(textbox(sl, 10.90, y + 0.10, 1.90, 1.00, deg,
                                      size=21, bold=True, color=GREEN,
                                      align=PP_ALIGN.CENTER,
                                      anchor=MSO_ANCHOR.MIDDLE))
                return shapes

            steps.append(capture(sl, one))

        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 6.22, 10.10,
            "Three ways to say the same amount of turn.", size=21, h=0.62)))
        return steps

    return built(
        prs, "Three Ways to Say the Same Turn", "teacher", draw,
        [
            "SAY:",
            "- Everything this week has been the same idea with different names.",
            "- A quarter turn is a right angle. In degrees that is 90.",
            "- A half turn is a straight angle. That is 180 degrees.",
            "- A full turn is a revolution. All the way round is 360 degrees.",
            "",
            "DO:",
            "- Make each turn with your arm as it appears.",
            "- Choral read each row across: turn, name, degrees.",
            "",
            "CLICK 1 - the quarter turn row.",
            "CLICK 2 - the half turn row.",
            "CLICK 3 - the full turn row.",
            "CLICK 4 - the big idea of the week.",
            "",
            "TEACHER NOTES:",
            "This is review, not new content. Degrees stay in the Spicy band, but",
            "every student should see the three columns line up.",
        ],
        prompt="Turn, angle name, degrees. Same amount of turn, three names.",
    )


def i_do_2(prs):
    def draw(sl):
        V.angle_figure(sl, 3.30, 4.55, 1.75, 12, 152)
        return [
            capture(sl, lambda: (
                V.tester_on_angle(sl, 3.30, 4.55, 1.75, 12, 152, tester=1.15)
                + [textbox(sl, 6.30, 2.05, 6.40, 0.62,
                           "Step 1: is it bigger than a right angle? Yes, well "
                           "past it.", size=19, color=BLACK)])),
            capture(sl, lambda: (
                V.angle_shapes(V.angle_figure(sl, 3.30, 4.55, 1.75, 12, 168,
                                              shade=False, arm_color=RED,
                                              arm_width=2.5, arc=False, dot=False))
                + [textbox(sl, 6.30, 2.80, 6.40, 0.62,
                           "Step 2: is it a straight line yet? No, there is still "
                           "a bend.", size=19, color=BLACK)])),
            capture(sl, lambda: [textbox(
                sl, 6.30, 3.55, 6.40, 0.62,
                "Step 3: so it is obtuse, and it is much closer to straight than "
                "to a right angle.", size=19, color=BLACK)]),
            capture(sl, lambda: V.answer_banner(
                sl, 6.30, 4.40, 6.40,
                "Obtuse - about 150 degrees.", size=24, h=0.66)),
            capture(sl, lambda: V.rule_banner(
                sl, 6.30, 5.24, 6.40,
                "Say what you compared it to, every time.", size=19, h=0.62)),
        ]

    return built(
        prs, "Estimating: Say What You Compared It To", "teacher", draw,
        [
            "SAY:",
            "- Watch me think this one through out loud.",
            "- First: is it bigger than a right angle? I hold my tester up. Yes.",
            "- Second: are the arms in a straight line? No, I can still see a bend.",
            "- So it is obtuse. And it is much closer to straight than to a right",
            "  angle, so I would say about 150 degrees.",
            "",
            "DO:",
            "- Hold a real tester and a ruler against the screen as you talk.",
            "- Have students say the three steps back to you.",
            "",
            "CLICK 1 - compare to a right angle.",
            "CLICK 2 - compare to a straight angle.",
            "CLICK 3 - the reasoning.",
            "CLICK 4 - the estimate.",
            "CLICK 5 - the sentence to use.",
            "",
            "TEACHER NOTES:",
            "The three-step think-aloud is the thing to model. Students who can",
            "say what they compared it to will estimate well; students who cannot",
            "are guessing.",
        ],
        prompt="Watch how I work out a sensible estimate for this angle.",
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
                [V.ring(sl, 0.80 + 2 * 2.85 + 1.325, 3.15, 2.75, 2.32,
                        color=GREEN)]
                + V.answer_banner(sl, 0.80, 4.42, 5.55,
                                  "C - a three-quarter turn.", size=22, h=0.66))),
            capture(sl, lambda: [textbox(
                sl, 6.55, 4.40, 6.15, 0.70,
                ["North to east to south to west is three quarter turns.",
                 "That is 270 degrees, and a reflex angle."],
                size=18, bold=True, color=CHALK, space_after=3)]),
        ]

    return hinge(
        prs, "Which turn takes north to west?",
        "The skater starts facing north and turns CLOCKWISE until she faces "
        "west. Show me A, B, C or D.",
        draw,
        "Turning the short way round",
        "Students who choose A went anticlockwise: north straight round to west "
        "is only a quarter turn that way. The question says clockwise, so the "
        "skater has to go north, east, south, west - three quarter turns.",
        [
            "SAY:",
            "- Stand up. Face the front. That is north.",
            "- Now turn clockwise until you are facing west.",
            "- How much of a turn was that? Write the letter on your board.",
            "",
            "DO:",
            "- Have the whole class physically make the turn before answering.",
            "- Label the four walls north, east, south and west if that helps.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - why it is three quarter turns.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        for index, (label, fraction) in enumerate(
                (("start: facing north", 0.0), ("quarter turn: east", 0.25),
                 ("half turn: south", 0.5), ("three-quarter turn: west", 0.75))):
            x = 1.90 + index * 3.05
            V.turn_dial(sl, x, 3.90, 0.95, fraction, start_label=False)
            textbox(sl, x - 1.50, 5.05, 3.00, 0.42, label, size=16, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.60, 11.60, 1.10,
                ["Clockwise means the way the hands on a clock go.",
                 "Going clockwise from north you pass east, then south, before "
                 "you reach west.",
                 "That is three quarter turns, not one."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Which Way Is Clockwise?",
        "Count the quarter turns as you pass each direction.",
        draw,
        [
            "SAY:",
            "- Stand up and face the front. We will do this together.",
            "- Clockwise is the way the hands on a clock go. Turn that way.",
            "- One quarter turn. You are facing east.",
            "- Another quarter. South. Another quarter. West.",
            "- Three quarter turns to get there going clockwise.",
            "",
            "DO:",
            "- Label the four walls of the room north, east, south and west.",
            "- Walk the class through it twice.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.path_grid(sl, 1.10, 2.15, 6, 5, 0.58, start=(0, 4),
                    steps=[((0, 4), (0, 1), "forward"),
                           ((0, 1), (3, 1), "turn 1"),
                           ((3, 1), (3, 3), "turn 2"),
                           ((3, 3), (5, 3), "turn 3")],
                    label="the robot's path")

        lines = [
            "Turn 1: the robot was going up, then went right. A quarter turn "
            "clockwise - a right angle.",
            "Turn 2: going right, then down. Another quarter turn clockwise - "
            "another right angle.",
            "Turn 3: going down, then right. A quarter turn anticlockwise - "
            "still a right angle.",
        ]
        steps = []
        for index, text in enumerate(lines):
            steps.append(capture(sl, lambda index=index, text=text: textbox(
                sl, 5.60, 2.20 + index * 1.10, 7.10, 1.00, text, size=19,
                color=BLACK)))
        steps.append(capture(sl, lambda: V.answer_banner(
            sl, 5.60, 5.62, 7.10, "Three turns, three right angles.", size=22,
            h=0.66)))
        return steps

    return built(
        prs, "We Do: Naming the Turns on a Robot's Path", "turntalk", draw,
        [
            "SAY:",
            "- The green dot is where the robot starts. Follow the red path.",
            "- At the first corner, which way was it going, and which way now?",
            "- Turn and talk. Name the turn and the angle.",
            "- Watch turn 3 carefully. Is it clockwise or anticlockwise?",
            "",
            "DO:",
            "- Trace the path with your finger on the screen.",
            "- Have a student walk the path on the classroom floor.",
            "",
            "CLICK 1 - turn 1.",
            "CLICK 2 - turn 2.",
            "CLICK 3 - turn 3.",
            "CLICK 4 - what all three turns have in common.",
            "",
            "TEACHER NOTES:",
            "Turn 3 goes the other way but is still a right angle. That is the",
            "point to draw out: direction and size are two different things.",
        ],
        prompt="Follow the path. Name each turn and the angle it makes.",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

SHAPES = {
    "A": [(0.35, 0.10), (1.65, 0.10), (1.65, 1.40), (0.35, 1.40)],
    "B": [(0.25, 0.15), (1.35, 0.15), (1.80, 1.40), (0.25, 1.40)],
    "C": [(0.55, 0.15), (1.85, 0.15), (1.40, 1.40), (0.10, 1.40)],
    "D": [(1.00, 0.10), (1.80, 0.78), (1.00, 1.45), (0.20, 0.78)],
}


def hinge_2(prs):
    def draw(sl):
        for index, letter in enumerate("ABCD"):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.05, 2.65, 2.20, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.10, 2.08, 0.60, 0.42, letter, size=22, bold=True,
                    color=V.BLUE)
            V.polygon_angles(sl, [(x + dx + 0.20, 2.55 + dy)
                                  for dx, dy in SHAPES[letter]])

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2.85 + 1.325, 3.15, 2.75, 2.32, color=GREEN)]
                + V.answer_banner(sl, 0.80, 4.42, 5.55,
                                  "B has exactly two right angles.", size=21,
                                  h=0.66))),
            capture(sl, lambda: (
                V.polygon_shapes(V.polygon_angles(
                    sl, [(0.80 + 2.85 + dx + 0.20, 2.55 + dy)
                         for dx, dy in SHAPES["B"]],
                    marked={0: "", 3: ""}, arc_r=0.26))
                + [textbox(sl, 6.55, 4.40, 6.15, 0.70,
                           ["Only the two corners on the left are square.",
                            "A four-sided shape does not have to have four."],
                           size=18, bold=True, color=CHALK, space_after=3)])),
        ]

    return hinge(
        prs, "Which shape has TWO right angles?",
        "Exactly two, no more. Use your tester on the screen. Show me A, B, C "
        "or D.",
        draw,
        "Every four-sided shape has four right angles",
        "Students who choose A are running on the rectangle they picture when "
        "they hear four sides. Four sides guarantees the angles add to 360, not "
        "that any of them are right angles. Hand them the tester and make them "
        "check corner by corner.",
        [
            "SAY:",
            "- Four shapes. Only one has exactly two right angles.",
            "- Test every corner, not just the ones that look square.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Testers up against the screen.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the two right angles marked on B.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        for index, (letter, caption) in enumerate(
                (("A", "four right angles"), ("B", "exactly two"),
                 ("C", "none at all"))):
            x = 1.40 + index * 3.90
            V.polygon_shapes(V.polygon_angles(
                sl, [(x + dx * 1.35, 2.60 + dy * 1.35)
                     for dx, dy in SHAPES[letter]],
                marked=({0: "", 1: "", 2: "", 3: ""} if letter == "A"
                        else {0: "", 3: ""} if letter == "B" else {}),
                arc_r=0.30))
            textbox(sl, x - 0.40, 4.85, 3.40, 0.42, caption, size=18, bold=True,
                    color=V.RIGHT_MARK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.40, 11.60, 1.10,
                ["All three shapes have four sides and four corners.",
                 "The number of right angles is different every time.",
                 "Check every corner with your tester before you count."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Counting Right Angles",
        "Test every corner. Count only the square ones.",
        draw,
        [
            "SAY:",
            "- Three shapes. Every one has four sides.",
            "- The first has four right angles. Test each corner with me.",
            "- The second has only two. Which two?",
            "- The third has none at all, even though it has four corners.",
            "",
            "DO:",
            "- Hold your tester on every corner of every shape.",
            "- Count out loud as a class.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.68,
            "A skater does a half turn, then a quarter turn the same way. "
            "Name the whole turn.", size=15, bold=True, color=CHALK)
    V.turn_dial(sl, px + 1.30, py + 1.85, 0.86, 0.75, start_label=False)
    textbox(sl, px + 2.42, py + 0.86, 2.45, 1.90,
            ["Step 1: half turn = 2 quarters.",
             "Step 2: 2 quarters + 1 quarter = 3 quarters.",
             "Step 3: three-quarter turn.",
             "Step 4: that is a reflex angle."],
            size=14, color=BLACK, space_after=6)
    textbox(sl, px + 0.22, py + 2.92, 4.60, 0.44,
            "Answer: a three-quarter turn, reflex", size=19, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 3.36, 4.60, 0.34,
            "Draw the dial, then write the turn and the angle name.", size=14,
            color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(a) You face the whiteboard, then turn to face the back "
                         "wall. Name the turn.",
                         "(b) A tap needs two quarter turns to open. What turn is "
                         "that altogether?",
                         "(c) The minute hand moves from 12 to 3. Name the turn "
                         "and name the angle."],
                        size=17, color=BLACK, space_after=5)]

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(d) A robot faces east and makes three quarter turns "
                         "clockwise. Which way does it end up facing?",
                         "(e) Draw a path on grid paper with one right-angle turn "
                         "and one turn that is not a right angle. Name both.",
                         "(f) Sketch the angle a door makes when it is opened just "
                         "past a right angle. Name it."],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Turns and Angles in Real Life",
        ["Draw the turn", "Count the quarters", "Name the turn and the angle"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Turns you can act out",
             "draw": mild},
            {"tier": "warm", "label": "Part 2", "blurb": "Now draw and name",
             "draw": warm},
        ],
        "Draw each turn, then write the turn and the angle name.",
        [
            "SAY:",
            "- Today you choose which of the week's tools to use.",
            "- Draw the dial or the picture first, then write both names.",
            "- Part 1 you can act out with your body if it helps.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides - this is the main task.",
            "- Let students stand up to act out Part 1.",
            "- Print the Enabling Scaffold for anyone who needs the dials drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) a half turn, a straight angle. (b) a half turn.",
            "(c) a quarter turn, a right angle.",
            "Part 2 answers: (d) north. (e) any path with one 90 degree turn and",
            "one that is not. (f) an obtuse angle.",
            "",
            "WATCH FOR:",
            "- Students giving only the turn or only the angle name. The task",
            "  asks for both.",
        ],
    )


def _worked_2(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.34,
            "New move: construct, then justify.", size=16, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)
    V.protractor(sl, px + 2.50, py + 1.86, 0.92, arm=140, reading="140 degrees")
    textbox(sl, px + 0.22, py + 2.76, 4.60, 0.80,
            ["Construct: draw one arm, middle of the protractor on the vertex, "
             "mark 140, then join it up.",
             "Justify: say what you compared it to."],
            size=14, color=BLACK, align=PP_ALIGN.CENTER, space_after=4)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(g) Draw a four-sided shape with exactly one right "
                         "angle. Mark it.",
                         "(h) Design a robot path with three turns. Name every "
                         "turn and every angle.",
                         "(i) Jo says an angle gets bigger if you draw its arms "
                         "longer. Draw two angles that show Jo is wrong."],
                        size=17, color=BLACK, space_after=5)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(j) Construct angles of 35, 90 and 140 degrees. Name "
                         "each one and say how you know.",
                         "(k) Can a triangle have two right angles? Draw your "
                         "attempt and explain what goes wrong.",
                         "(l) Design a four-sided shape where the angles are "
                         "acute, acute, obtuse and reflex. Measure to prove it."],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Design and Justify",
        ["Draw it", "Name every angle", "Explain how you know"],
        "New move - construct, then justify", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Open-ended design",
             "draw": warm},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: construct, measure, justify", "draw": spicy,
             "size": 16},
        ],
        "Draw it, name every angle, then write how you know.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- These questions have more than one right answer.",
            "- Whatever you draw, you have to say how you know.",
            "- The tip box shows how to construct an angle with a protractor.",
            "",
            "DO:",
            "- Protractors and rulers out for the Extension.",
            "- Ask three students to show their Part 3 answers at the end.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers vary. (g) any quadrilateral with one square corner.",
            "(i) two angles with the same opening and different arm lengths.",
            "Extension: (k) no - two right angles already use up 180 degrees, so",
            "the third angle would be nothing and the sides would never meet.",
            "(l) the four angles must total 360 degrees.",
            "",
            "WATCH FOR:",
            "- Answers with a drawing but no reasoning. The justification is the",
            "  part being assessed today.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Angles: Review and Apply",
    header_notes=[
        "SAY:",
        "- Last session of the week. No new ideas today.",
        "- Today you choose which of the week's tools to use.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 1, Session 4 of 4. This is the review and application",
        "lesson. The explicit teaching revisits the two moves students wobbled",
        "on this week: linking turn language to angle names, and estimating with",
        "a reason.",
        "Paper testers, rulers and grid books out. Protractors for the students",
        "on the Extension.",
    ],
    review_focus="Estimating Capacity from Familiar Items",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Estimating how much things hold.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the capacity unit. Ask what they compared it to",
        "each time - that is the same reasoning today's lesson wants.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Angles All Around Us",
    launch_materials="Paper testers, rulers, and protractors for the Extension",
    launch_notes=[
        "SAY:",
        "- For the Launch you just need your eyes and your voice.",
        "",
        "DO:",
        "- Testers on desks from the start of the lesson.",
        "- Set out protractors and rulers for the students who will reach the",
        "  Extension.",
    ],
    launch=launch,
    intention="We are learning to choose what we know about turns, right angles "
              "and angle names to solve problems.",
    criteria=["I can name a quarter turn, a half turn and a full turn.",
              "I can use a right angle to compare and name any angle.",
              "I can estimate an angle and explain how I worked it out."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "Nothing here is new. The first criterion is Monday's work, the second",
        "is Tuesday and Wednesday, and the third is the reasoning that today's",
        "core activity is really assessing.",
    ],
    word_a="Estimate",
    word_b="Revolution",
    mini_a=mini_estimate,
    mini_b=mini_revolution,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_estimate,
    vocab_b=vocab_revolution,
    explore_title="Choosing the Right Tool for the Angle",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your tester, your ruler and your grid book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the dials and shapes drawn. Click the link to open it.",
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
    exit_questions=("A door opens from closed until it is just past a square "
                    "corner. Name the angle and say how you know.",
                    "Draw a shape with exactly two right angles. Mark them."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=17,
    exit_notes=[
        "SAY:",
        "- Last task of the week, on your whiteboard.",
        "- Both questions need a reason or a mark on your drawing.",
        "",
        "DO:",
        "- 4 minutes, silent and independent.",
        "- Testers stay on the desk - they can use them.",
        "",
        "TEACHER NOTES:",
        "Answers: obtuse, because it is past a right angle but the door is not",
        "flat against the wall. Any shape with two square corners marked.",
        "",
        "WATCH FOR:",
        "- Question 1 is the one to record. A student who names it obtuse AND",
        "  says what they compared it to has met the Level 4 descriptor.",
    ],
    reflect_criteria=["I can name a quarter turn, a half turn and a full turn.",
                      "I can use a right angle to compare and name any angle.",
                      "I can estimate an angle and explain how I worked it out."],
    reflect_question="Turn and talk: which angle name was the trickiest this week?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner which name was trickiest, and why.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take three partner answers before you finish the week.",
        "",
        "TEACHER NOTES:",
        "Reflex and obtuse are the two that usually come up. Note who is still",
        "unsure - they will need the naming ladder again when angles return.",
    ],
)
