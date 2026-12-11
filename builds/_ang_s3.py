"""
Session 3 - Naming Angles (Year 3/4, Term 4 Week 1).

Core descriptor: VC2M4M04 - estimate and compare angles using angle names
including acute, obtuse, straight angle, reflex and revolution, and recognise
their relationship to a right angle.

Floor: VC2M2M05 / VC2M3M05 - smaller than, the same as, bigger than a right
angle, which is exactly where Session 2 finished. Every name in this session is
defined by where it sits against the right angle, so the Mild set never needs a
degree.

Ceiling: VC2M5M04 - the degree ranges behind each name, and a protractor.
"""

from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, capture, textbox,
)
import _ang_vis as V
import _cap_vis as C
from _ang_common import (
    built, hinge, reteach, review_slide, vocab_card, you_do_slide,
)

# The naming ladder, in the order it is taught: every name is fixed by where it
# sits against a right angle.
LADDER = [
    ("acute", 12, 45, "smaller than a right angle"),
    ("right", 0, 90, "exactly a right angle"),
    ("obtuse", 10, 128, "between a right angle and a straight angle"),
    ("straight", 0, 180, "a half turn"),
    ("reflex", 0, 245, "bigger than a straight angle"),
    ("revolution", 90, 359, "a full turn"),
]


# ======================================================================================
# Daily Review - which metric unit measures capacity
# ======================================================================================

def _spoon(sl, x, y, w, h):
    C.spoon(sl, x + w / 2.0, y + h * 0.45, 1.60)


def _carton(sl, x, y, w, h):
    C.carton(sl, x + w / 2.0 - 0.60, y + 0.25, 1.20, h - 0.70)


def _bucket(sl, x, y, w, h):
    C.bucket(sl, x + w / 2.0 - 0.80, y + 0.35, 1.60, h - 0.85)


def _bottle(sl, x, y, w, h):
    C.bottle(sl, x + w / 2.0 - 0.45, y + 0.20, 0.90, h - 0.55)


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Which Unit Measures Capacity?",
        "Millilitres for small amounts, litres for large ones. Remember 1 litre "
        "is 1000 millilitres.",
        [
            {"q": "A teaspoon of medicine", "a": "millilitres (mL)",
             "draw": _spoon},
            {"q": "A carton of milk", "a": "litres (L)", "draw": _carton},
            {"q": "A mop bucket", "a": "litres (L)", "draw": _bucket},
            {"q": "A small bottle of eye drops", "a": "millilitres (mL)",
             "draw": _bottle},
        ],
        [
            "SAY:",
            "- Daily Review. Which unit would you use to measure how much this",
            "  holds?",
            "- Millilitres for small amounts. Litres for large ones.",
            "- Write mL or L on your board.",
            "",
            "DO:",
            "- Hold up a real teaspoon and a real milk carton if you have them.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Push for a rough amount as well as the unit: a teaspoon is about",
            "5 mL, a milk carton is 1 or 2 L, a mop bucket is about 10 L.",
            "",
            "WATCH FOR:",
            "- Students choosing litres for everything. Ask how many of that item",
            "  it would take to fill a 1 litre bottle.",
        ],
        question_size=17,
        answer_size=19,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, three digits, with renaming
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Three Digits with Renaming"

FLUENCY_MODEL = dict(
    title="I Do: 452 - 128",
    icon_name="teacher",
    headers=["H", "T", "O"],
    top=["4", "5", "2"],
    bottom=["1", "2", "8"],
    steps=[
        {"ring": 2,
         "text": "Ones first. 2 ones take away 8 ones. 2 is not enough."},
        {"above": {1: "4", 2: "12"}, "strike": [1, 2],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "Take 1 ten from the 5 tens. 5 tens becomes 4 tens, and the "
                 "ones column becomes 12."},
        {"ans": (2, "4"), "text": "Now 12 ones take away 8 ones leaves 4 ones."},
        {"ring": 1, "ans": (1, "2"),
         "text": "Tens: 4 tens take away 2 tens leaves 2 tens."},
        {"ring": 0, "ans": (0, "3"),
         "text": "Hundreds: 4 take away 1 leaves 3 hundreds."},
    ],
    answer="452 - 128 = 324",
    check="Check: 324 + 128 = 452.",
    note_lines=[
        "SAY:",
        "- Today the ones column is not big enough, so we rename.",
        "- 2 ones take away 8 ones. We cannot do it yet.",
        "- Take 1 ten from the tens column. That 1 ten becomes 10 ones.",
        "- 5 tens becomes 4 tens. 2 ones becomes 12 ones.",
        "- Now 12 take away 8 is 4. Keep going, left across the columns.",
        "",
        "DO:",
        "- Cross out the 5 and write 4 above it as you say it.",
        "- Cross out the 2 and write 12 above it.",
        "",
        "CLICK 1 - the ones column is not big enough.",
        "CLICK 2 - the rename.",
        "CLICK 3 - the ones answer.",
        "CLICK 4 - the tens column.",
        "CLICK 5 - the hundreds column.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, not borrow. Nothing is being lent - a ten is being changed",
        "into ten ones. The total has not changed at all.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 635 - 217",
    icon_name="whiteboard",
    headers=["H", "T", "O"],
    top=["6", "3", "5"],
    bottom=["2", "1", "7"],
    steps=[
        {"ring": 2, "text": "5 ones take away 7 ones. Not enough."},
        {"above": {1: "2", 2: "15"}, "strike": [1, 2],
         "flag": "Rename: 1 ten becomes 10 ones.",
         "text": "3 tens becomes 2 tens. The ones column becomes 15."},
        {"ans": (2, "8"), "text": "15 ones take away 7 ones leaves 8 ones."},
        {"ring": 1, "ans": (1, "1"), "text": "2 tens take away 1 ten leaves 1 ten."},
        {"ring": 0, "ans": (0, "4"),
         "text": "6 hundreds take away 2 hundreds leaves 4 hundreds."},
    ],
    answer="635 - 217 = 418",
    check="Check: 418 + 217 = 635.",
    note_lines=[
        "SAY:",
        "- Your turn. Set it out on your whiteboard.",
        "- Check the ones column first. Is the top digit big enough?",
        "- If it is not, rename. Show your crossing out.",
        "- Boards up when you have all three columns.",
        "",
        "DO:",
        "- 2 minutes. Look for the crossed-out ten on every board.",
        "",
        "CLICK 1 - the ones column is not big enough.",
        "CLICK 2 - the rename.",
        "CLICK 3 - the ones answer.",
        "CLICK 4 - the tens column.",
        "CLICK 5 - the hundreds column.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards showing 622. That is the smaller digit taken from the bigger",
        "  one in each column, ignoring the rename.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Subtraction with Renaming",
    worked=dict(
        headers=["H", "T", "O"],
        top=["7", "4", "3"],
        bottom=["2", "1", "6"],
        answer=["5", "2", "7"],
        above={1: "3", 2: "13"},
        strikes=(1, 2),
        caption="743 - 216 = 527",
        hints=[
            "Ones first. If the top digit is too small, rename.",
            "1 ten becomes 10 ones. Cross out and write the new digits.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("52 - 27", "25"),
        ("341 - 118", "223"),
        ("562 - 235", "327"),
        ("724 - 316", "408"),
        ("835 - 247", "588"),
        ("613 - 158", "455"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Every one needs at least one rename. Show your crossing out.",
        "- Numbers 5 and 6 need two renames. Take them slowly.",
        "",
        "DO:",
        "- 8 minutes. Walk the room looking for crossed-out digits.",
        "- Reveal the answers one at a time and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Numbers 5 and 6 rename twice. In 613 - 158 the tens column is a zero",
        "after the first rename, so a hundred has to be renamed as well.",
    ],
    footer="Show your renaming, not just the answer.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    cases = [(2.30, 20, 38, "smaller than a right angle"),
             (6.65, 12, 90, "the same as a right angle"),
             (11.00, 8, 140, "bigger than a right angle")]

    def draw(sl):
        steps = []
        for x, base, size, verdict in cases:
            steps.append(capture(sl, lambda x=x, base=base, size=size,
                                 verdict=verdict: (
                V.angle_shapes(V.angle_figure(sl, x, 4.10, 1.40, base, size,
                                              square=(size == 90)))
                + [textbox(sl, x - 2.00, 4.44, 4.00, 0.42, verdict, size=17,
                           bold=True, color=CHALK, align=PP_ALIGN.CENTER)])))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.40, 10.10,
            "Today every one of these gets its own name.", size=22, h=0.70)))
        return steps

    return built(
        prs, "Arm Angles", "choral", draw,
        [
            "SAY:",
            "- Both arms out in front of you. Make an angle with them.",
            "- Now make one smaller than a right angle. Show me.",
            "- Now exactly a right angle. Now bigger than a right angle.",
            "- You can already sort them. Today we learn what to call them.",
            "",
            "DO:",
            "- Make each angle with your own arms and have the class copy.",
            "- Choral response for smaller, same or bigger before each click.",
            "",
            "CLICK 1 - smaller than a right angle.",
            "CLICK 2 - the same as a right angle.",
            "CLICK 3 - bigger than a right angle.",
            "CLICK 4 - what today is about.",
            "",
            "TEACHER NOTES:",
            "This is Session 2's skill used as the way in. If a class was shaky",
            "on the tester yesterday, hand the testers out for this Launch.",
        ],
        prompt="Make each angle with your arms. Smaller, the same, or bigger?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_acute(sl, cx, top, cw, ch):
    V.angle_figure(sl, cx - 0.75, top + ch * 0.74, 1.55, 10, 42)


def mini_obtuse(sl, cx, top, cw, ch):
    V.angle_figure(sl, cx - 0.60, top + ch * 0.74, 1.45, 10, 130)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two new names today. Read them with me.",
    "- Acute. A narrow angle, smaller than a right angle.",
    "- Obtuse. A wide angle, bigger than a right angle.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Make an acute angle with two fingers, then open them to obtuse.",
    "",
    "TEACHER NOTES:",
    "A cute little angle is a memory hook that works, but make sure the",
    "definition students say is smaller than a right angle.",
]


def vocab_acute(prs):
    def example(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.85, y + 2.20, 1.85, 8, 40)
        V.tester_on_angle(sl, x + 0.85, y + 2.20, 1.85, 8, 40, tester=1.20)
        textbox(sl, x + 0.30, y + 2.36, 4.60, 0.36,
                "it fits inside the right angle", size=15, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.85, y + 2.20, 1.85, 8, 125)
        textbox(sl, x + 0.30, y + 2.36, 4.60, 0.36,
                "wider than a right angle", size=15, bold=True, color=RED,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Acute angle",
        "An acute angle is smaller than a right angle. It is a narrow angle.",
        ["The angle fits inside the right-angle tester.",
         "The corner of a slice of pizza is usually acute."],
        ["This angle is wider than a right angle.",
         "The tester would not cover it, so it is not acute."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Acute. Say it with me.",
            "- An acute angle is smaller than a right angle.",
            "- Look at the example. The tester covers it, with room to spare.",
            "- Now the non-example. Would the tester cover that one?",
            "",
            "DO:",
            "- Hold up your paper tester over each one on the screen.",
            "- Make an acute angle with two fingers.",
            "",
            "TEACHER NOTES:",
            "Keep the tester in the definition. Acute is not just narrow, it is",
            "narrower than a right angle.",
        ],
    )


def vocab_obtuse(prs):
    def example(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.85, y + 2.20, 1.85, 8, 132)
        V.tester_on_angle(sl, x + 0.85, y + 2.20, 1.85, 8, 132, tester=1.20)
        textbox(sl, x + 0.30, y + 2.36, 4.60, 0.36,
                "wider than the right angle, but not a straight line", size=15,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.85, y + 2.20, 1.85, 0, 180)
        textbox(sl, x + 0.30, y + 2.36, 4.60, 0.36,
                "this is a straight angle, not obtuse", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Obtuse angle",
        "An obtuse angle is bigger than a right angle but smaller than a "
        "straight angle.",
        ["The tester fits inside it, with room left over.",
         "The angle of a reclining chair back is usually obtuse."],
        ["The two arms make one straight line.",
         "That is a straight angle - a half turn - not an obtuse angle."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Obtuse. Say it with me.",
            "- An obtuse angle is bigger than a right angle.",
            "- But it stops before the arms make a straight line.",
            "- Look at the non-example. Those arms are in a straight line.",
            "",
            "DO:",
            "- Open two fingers past a right angle, then all the way flat.",
            "- Ask: when did it stop being obtuse?",
            "",
            "TEACHER NOTES:",
            "Obtuse has two boundaries, not one. Bigger than a right angle AND",
            "smaller than a straight angle. Students who only hold the first half",
            "will call a reflex angle obtuse.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        steps = []
        for index, (name, base, size, note) in enumerate(LADDER):
            x = 0.55 + index * 2.09
            steps.append(capture(sl, lambda x=x, name=name, base=base, size=size,
                                 note=note: V.tile_shapes(V.angle_tile(
                sl, x, 1.98, 1.95, 2.72, base, size, title=name, title_size=16,
                caption=None, tint=V.PALE_BLUE, edge=V.BLUE))
                + [textbox(sl, x - 0.10, 4.76, 2.15, 0.86, note, size=14,
                           bold=True, color=CHALK, align=PP_ALIGN.CENTER)]))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.76, 10.10,
            "Every name is fixed by where it sits against a right angle.",
            size=21, h=0.66)))
        return steps

    return built(
        prs, "The Naming Ladder", "teacher", draw,
        [
            "SAY:",
            "- Six names, and every one is decided by the right angle.",
            "- Acute. Smaller than a right angle.",
            "- Right. Exactly a right angle, a quarter turn.",
            "- Obtuse. Bigger than a right angle but not yet a straight line.",
            "- Straight. The arms make one line. That is a half turn.",
            "- Reflex. Bigger than a straight angle.",
            "- Revolution. A full turn, right back to the start.",
            "",
            "DO:",
            "- Hold your tester against each one as it appears.",
            "- Choral read each name as it lands.",
            "",
            "CLICK 1 - acute.",
            "CLICK 2 - right.",
            "CLICK 3 - obtuse.",
            "CLICK 4 - straight.",
            "CLICK 5 - reflex.",
            "CLICK 6 - revolution.",
            "CLICK 7 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Leave all six on screen for the rest of the lesson. Students should",
            "be looking back at this ladder during the We Do and Your Turn.",
        ],
        prompt="Watch the orange part grow. Each new name is a bigger turn.",
    )


def i_do_2(prs):
    def draw(sl):
        rect = [(1.05, 2.55), (3.65, 2.55), (3.65, 4.35), (1.05, 4.35)]
        tri = [(5.05, 4.35), (7.85, 4.35), (5.95, 2.55)]
        dart = [(9.00, 2.50), (12.55, 3.55), (9.00, 4.60), (10.15, 3.55)]
        return [
            capture(sl, lambda: V.polygon_shapes(V.polygon_angles(
                sl, rect, marked={0: "right", 1: "right", 2: "right", 3: "right"},
                label="rectangle", name_size=13, arc_r=0.30))),
            capture(sl, lambda: V.polygon_shapes(V.polygon_angles(
                sl, tri, marked={0: "acute", 1: "acute", 2: "acute"},
                label="triangle", name_size=13, arc_r=0.38))),
            capture(sl, lambda: V.polygon_shapes(V.polygon_angles(
                sl, dart, marked={0: "acute", 3: "reflex"},
                label="dart", name_size=13, arc_r=0.34, label_gap=0.58))),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.50, 10.10,
                "Name the angle INSIDE the shape, where the orange arc is.",
                size=21, h=0.66)),
        ]

    return built(
        prs, "Naming the Angles Inside a Shape", "teacher", draw,
        [
            "SAY:",
            "- Shapes are made of angles. Let's name the ones inside each shape.",
            "- The rectangle. Four corners, and every one is a right angle.",
            "- The triangle. All three corners are smaller than a right angle.",
            "- The dart. Look at this corner - it bends back on itself.",
            "- That inside angle is bigger than a straight angle. It is reflex.",
            "",
            "DO:",
            "- Trace each orange arc with your finger before you name it.",
            "- Use the tester on the triangle's corners.",
            "",
            "CLICK 1 - the rectangle's angles.",
            "CLICK 2 - the triangle's angles.",
            "CLICK 3 - the dart's angles, including the reflex one.",
            "CLICK 4 - which angle we name.",
            "",
            "TEACHER NOTES:",
            "The dart is the one that teaches reflex. Its inside corner is more",
            "than a straight angle. Point at the arc, not the point of the shape.",
        ],
        prompt="Which angle are we naming? The one inside the shape.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        V.panel(sl, 0.95, 2.02, 4.20, 2.30, fill=V.PALE_BLUE, line=V.BLUE)
        V.angle_figure(sl, 2.35, 3.95, 1.45, 22, 125)

        names = ["A  acute", "B  right", "C  obtuse", "D  reflex"]
        for index, text in enumerate(names):
            x = 5.55 + (index % 2) * 3.65
            y = 2.02 + (index // 2) * 0.72
            V.panel(sl, x, y, 3.40, 0.60, fill=V.PALE_BLUE, line=V.BLUE)
            textbox(sl, x, y, 3.40, 0.60, text, size=21, bold=True, color=CHALK,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 5.55 + 1.70, 3.04, 3.50, 0.72, color=GREEN)]
                + V.answer_banner(sl, 5.55, 3.62, 7.05, "C - obtuse.", size=22,
                                  h=0.62))),
            capture(sl, lambda: (
                V.tester_on_angle(sl, 2.35, 3.95, 1.45, 22, 125, tester=1.00)
                + [textbox(sl, 5.55, 4.40, 7.05, 0.90,
                           ["Bigger than a right angle - so not acute, not right.",
                            "But the arms are not in a straight line either."],
                           size=17, bold=True, color=CHALK, space_after=4)])),
        ]

    return hinge(
        prs, "What is the name of this angle?",
        "Write A, B, C or D on your whiteboard.",
        draw,
        "Naming the reflex side by mistake",
        "Students who choose D are looking at the outside of the two arms - the "
        "big way round - instead of the shaded part. The orange arc says which "
        "angle we mean. Ask them to trace the arc with a finger before naming.",
        [
            "SAY:",
            "- One angle, four names to choose from.",
            "- Put your finger on the orange part. That is the angle we mean.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Testers on desks. Let them check against a right angle.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the tester, and why the other names do not fit.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        V.angle_figure(sl, 3.40, 4.10, 1.60, 22, 125)
        textbox(sl, 1.40, 4.70, 4.00, 0.42, "arc on the inside = obtuse",
                size=18, bold=True, color=V.SECTOR_EDGE, align=PP_ALIGN.CENTER)

        V.angle_figure(sl, 9.40, 4.10, 1.60, 147, 235)
        textbox(sl, 7.40, 4.70, 4.00, 0.42, "arc on the outside = reflex",
                size=18, bold=True, color=V.SECTOR_EDGE, align=PP_ALIGN.CENTER)

        textbox(sl, 0.95, 5.30, 11.60, 1.10,
                ["The two arms are in exactly the same place on both pictures.",
                 "Only the shaded part has changed - and that is what we name.",
                 "Always trace the arc with your finger before you choose a name."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Which Side Are We Naming?",
        "The same two arms make two different angles. The arc tells you which.",
        draw,
        [
            "SAY:",
            "- Look carefully. Both pictures have the arms in the same place.",
            "- On the left the shading is on the inside. That angle is obtuse.",
            "- On the right the shading is on the outside. That one is reflex.",
            "- Trace the arc with your finger before you name any angle.",
            "",
            "DO:",
            "- Draw one pair of arms on the board and shade each side in turn.",
            "- Have students trace the arc in the air with you.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    items = [("A", 15, 55, "acute"), ("B", 40, 90, "right"),
             ("C", 10, 145, "obtuse"), ("D", 0, 180, "straight"),
             ("E", 30, 260, "reflex")]

    def draw(sl):
        for index, (letter, base, size, name) in enumerate(items):
            V.angle_tile(sl, 0.75 + index * 2.48, 1.98, 2.30, 2.60, base, size,
                         title=letter, title_size=17, tint=V.PALE_BLUE,
                         edge=V.BLUE)

        steps = []
        for index, (letter, base, size, name) in enumerate(items):
            steps.append(capture(sl, lambda index=index, name=name: textbox(
                sl, 0.75 + index * 2.48, 4.70, 2.30, 0.52, name, size=22,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.46, 10.10,
            "Check against a right angle first, then choose the name.", size=21,
            h=0.66)))
        return steps

    return built(
        prs, "We Do: Name Each Angle", "turntalk", draw,
        [
            "SAY:",
            "- Five angles. We will name them together.",
            "- Angle A. Is it bigger or smaller than a right angle?",
            "- Smaller. So what do we call it? Say it with me.",
            "- Angle D. Look at the arms. What have they made?",
            "- Angle E. The arc is on the outside. What is that one called?",
            "",
            "DO:",
            "- Turn and talk before each reveal.",
            "- Testers up against the screen for A, B and C.",
            "",
            "CLICK 1 - angle A.",
            "CLICK 2 - angle B.",
            "CLICK 3 - angle C.",
            "CLICK 4 - angle D.",
            "CLICK 5 - angle E.",
            "CLICK 6 - the order to think in.",
            "",
            "TEACHER NOTES:",
            "B is tilted on purpose. If students miss it, go back to the",
            "Session 2 re-teach on tilted right angles.",
        ],
        prompt="Compare to a right angle first. Then choose the name.",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        V.panel(sl, 0.95, 2.02, 4.20, 2.30, fill=V.PALE_BLUE, line=V.BLUE)
        V.angle_figure(sl, 2.60, 3.72, 1.32, 8, 162)

        names = ["A  right", "B  obtuse", "C  straight", "D  reflex"]
        for index, text in enumerate(names):
            x = 5.55 + (index % 2) * 3.65
            y = 2.02 + (index // 2) * 0.72
            V.panel(sl, x, y, 3.40, 0.60, fill=V.PALE_BLUE, line=V.BLUE)
            textbox(sl, x, y, 3.40, 0.60, text, size=21, bold=True, color=CHALK,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 5.55 + 1.70, 3.04, 3.50, 0.72, color=GREEN)]
                + V.answer_banner(sl, 5.55, 3.62, 7.05, "B - obtuse.", size=22,
                                  h=0.62))),
            capture(sl, lambda: (
                V.angle_shapes(V.angle_figure(sl, 2.60, 3.72, 1.32, 8, 180,
                                              shade=False, arm_color=RED,
                                              arm_width=2.5, arc=False, dot=False))
                + [textbox(sl, 5.55, 4.40, 7.05, 0.90,
                           ["The red arm shows where a straight angle would be.",
                            "This angle has not reached it, so it is still obtuse."],
                           size=17, bold=True, color=CHALK, space_after=4)])),
        ]

    return hinge(
        prs, "This angle is very wide. Name it.",
        "Write A, B, C or D on your whiteboard.",
        draw,
        "Nearly straight is not straight",
        "Students who choose C are estimating by feel: it looks almost flat, so "
        "they call it straight. A straight angle is exactly a half turn, with "
        "the arms in one line. Anything short of that is still obtuse.",
        [
            "SAY:",
            "- This one is wide. Look carefully at the two arms.",
            "- Are they in a straight line, or not quite?",
            "- Write your letter. Boards up on three.",
            "",
            "DO:",
            "- Hold a ruler along one arm so they can see the gap.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - where a straight angle would actually be.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        for x, base, size, name in ((3.10, 8, 155, "obtuse"),
                                    (9.10, 0, 180, "straight angle")):
            V.angle_figure(sl, x, 4.00, 1.70, base, size)
            textbox(sl, x - 2.00, 4.42, 4.00, 0.44, name, size=21, bold=True,
                    color=V.SECTOR_EDGE, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.10, 11.60, 1.30,
                ["A straight angle is exactly a half turn. The two arms make one "
                 "straight line, with no bend at all.",
                 "If you can still see a bend at the vertex, it is obtuse - no "
                 "matter how small the bend is.",
                 "Lay a ruler along one arm to check."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Obtuse or Straight?",
        "A straight angle has no bend at the vertex at all.",
        draw,
        [
            "SAY:",
            "- Two angles. One is obtuse, one is a straight angle.",
            "- Put your finger on the vertex of the first one. Can you see a bend?",
            "- Yes. So it is obtuse, even though it is nearly flat.",
            "- Now the second one. One straight line. That is a straight angle.",
            "",
            "DO:",
            "- Lay a ruler along one arm of each angle on the screen.",
            "- Have students do the same with a ruler on their own drawing.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    V.angle_figure(sl, px + 1.35, py + 1.70, 1.30, 15, 118)
    V.tester_on_angle(sl, px + 1.35, py + 1.70, 1.30, 15, 118, tester=0.90)
    textbox(sl, px + 2.85, py + 0.30, 2.05, 1.65,
            ["Step 1: bigger than a right angle?  Yes.",
             "Step 2: are the arms in a straight line?  No.",
             "Step 3: so it is obtuse."],
            size=14, color=BLACK, space_after=6)
    textbox(sl, px + 0.22, py + 2.08, 4.60, 0.46, "Answer: obtuse", size=21,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 2.60, 4.60, 0.92,
            ["Copy the angle, mark the arc, then write the name.",
             "acute  -  right  -  obtuse  -  straight  -  reflex  -  revolution"],
            size=14, color=CHALK, align=PP_ALIGN.CENTER, space_after=4)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        made = []
        for index, (base, size) in enumerate(((12, 40), (35, 90), (8, 128),
                                              (20, 62))):
            made += V.tile_shapes(V.angle_tile(
                sl, x + 0.06 + index * 1.62, y, 1.50, h - 0.06, base, size,
                title="(%s)" % "abcd"[index], title_size=15))
        return made

    def warm(sl, x, y, w, h):
        made = []
        for index, (base, size) in enumerate(((0, 180), (25, 255), (90, 359),
                                              (48, 90))):
            made += V.tile_shapes(V.angle_tile(
                sl, x + 0.06 + index * 1.62, y, 1.50, h - 0.06, base, size,
                title="(%s)" % "efgh"[index], title_size=15))
        return made

    return you_do_slide(
        prs, "Your Turn (1 of 2): Naming Angles",
        ["Compare to a right angle", "Check for a straight line", "Write the name"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Acute, right or obtuse?",
             "draw": mild},
            {"tier": "warm", "label": "Part 2",
             "blurb": "Now the wider names as well", "draw": warm},
        ],
        "Copy each angle, mark the arc, then write its name.",
        [
            "SAY:",
            "- Your turn, in your grid book.",
            "- Copy each angle, shade the arc, then write the name underneath.",
            "- Part 1 uses three names. Part 2 needs the whole ladder.",
            "- The ladder from the I Do is still on the board if you need it.",
            "",
            "DO:",
            "- 10 minutes across both Your Turn slides.",
            "- Testers on desks the whole time.",
            "- Print the Enabling Scaffold for anyone who needs the names listed.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) acute, (b) right, (c) obtuse, (d) acute.",
            "Part 2 answers: (e) straight, (f) reflex, (g) revolution, (h) right.",
            "",
            "WATCH FOR:",
            "- (h) is a tilted right angle and (f) is shaded on the outside.",
            "  Those two sort the class.",
        ],
    )


def _worked_2(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.34,
            "Each name has a size in degrees.", size=16, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)
    V.degree_strip(sl, px + 0.28, py + 0.42, 4.50,
                   [("acute", "under 90", V.BLUE), ("right", "90", V.SECTOR_EDGE),
                    ("obtuse", "90 to 180", V.PURPLE),
                    ("straight", "180", GREEN)], h=0.50, size=12)
    V.protractor(sl, px + 2.50, py + 2.28, 0.94, arm=125, reading="125 degrees")
    textbox(sl, px + 0.22, py + 3.24, 4.60, 0.34,
            "125 is between 90 and 180, so it is obtuse.", size=15, color=BLACK,
            align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        made = [textbox(sl, x, y, w, 0.34,
                        "(i) Copy each shape and name every angle inside it.",
                        size=16, color=BLACK)]
        top = y + 0.44
        made += V.polygon_angles(
            sl, [(x + 0.30, top + 0.10), (x + 1.90, top + 0.10),
                 (x + 1.90, top + 1.30), (x + 0.30, top + 1.30)],
            label="rectangle")["shape"]
        # The apex sits inside the circle on the base, so this triangle really
        # does carry one obtuse angle for students to find.
        made += V.polygon_angles(
            sl, [(x + 2.45, top + 1.30), (x + 4.20, top + 1.30),
                 (x + 3.10, top + 0.62)], label="triangle")["shape"]
        made += V.polygon_angles(
            sl, [(x + 4.65, top + 0.08), (x + 6.45, top + 0.72),
                 (x + 4.65, top + 1.36), (x + 5.60, top + 0.72)],
            label="dart")["shape"]
        return made

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(j) Estimate each angle in Part 1 in degrees, then check "
                         "it with a protractor. Were you close?",
                         "(k) Construct an angle of 40 degrees and one of 150 "
                         "degrees. Name each one.",
                         "(l) Can a triangle have two obtuse angles? Draw and "
                         "explain your answer in two sentences."],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Angles Inside Shapes",
        ["Trace the inside arc", "Compare to a right angle", "Name it"],
        "New move - names and degrees", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Angles inside shapes",
             "draw": warm, "h": 2.76},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: degrees and the protractor", "draw": spicy,
             "size": 16, "h": 2.36},
        ],
        "Copy each shape, then name every angle inside it.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- Part 3: copy each shape and name the angle at every corner.",
            "- The dart has one corner that bends back. Look at it carefully.",
            "- The tip box teaches degrees for the Extension.",
            "",
            "DO:",
            "- Protractors out only for the students on the Extension.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: rectangle - four right angles. Triangle - two acute",
            "and one obtuse at the top. Dart - three acute angles and one reflex",
            "where it bends back in.",
            "Extension: (l) no - two obtuse angles already total more than 180",
            "degrees, so the third angle would have nothing left.",
            "",
            "WATCH FOR:",
            "- Students naming the dart's reflex corner as acute. They are naming",
            "  the outside. Send them back to the re-teach on which side.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Angles: Naming Angles",
    header_notes=[
        "SAY:",
        "- You can already sort angles against a right angle.",
        "- Today those angles get their proper names.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 1, Session 3 of 4. Everything today rests on Session 2 - if",
        "students cannot compare to a right angle, the names will be guesses.",
        "Paper testers out on desks for the whole lesson.",
        "The naming ladder from the first I Do should stay visible - leave it on",
        "a second screen or copy it onto the board.",
    ],
    review_focus="Which Unit Measures Capacity?",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Choosing the unit for capacity.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the capacity unit. Keep it brisk. Push for a",
        "rough amount as well as the unit.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Arm Angles",
    launch_materials="Paper right-angle testers from Session 2",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your arms, and your tester nearby.",
        "",
        "DO:",
        "- Have students find their paper tester from Session 2 first.",
        "- Spare squares of paper for anyone who has lost theirs.",
    ],
    launch=launch,
    intention="We are learning to name angles by comparing them to a right angle.",
    criteria=["I can say whether an angle is smaller than or bigger than a right "
              "angle.",
              "I can name an angle as acute, right, obtuse, straight, reflex or a "
              "revolution.",
              "I can estimate an angle's name and explain my reasoning."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is yesterday's skill, so everyone can reach it. The",
        "second is today's new learning. The third is the reasoning, and it is",
        "what the second hinge question checks.",
    ],
    word_a="Acute angle",
    word_b="Obtuse angle",
    mini_a=mini_acute,
    mini_b=mini_obtuse,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_acute,
    vocab_b=vocab_obtuse,
    explore_title="Naming Angles Against a Right Angle",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your tester, your whiteboard and your grid",
        "  book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the names listed on the page. Click the link to open it.",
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
    exit_questions=("Draw an obtuse angle. Mark the arc and label it.",
                    "Tia says any angle wider than a right angle is obtuse. "
                    "Is Tia right? Explain."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=17,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. The second one needs a reason.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "",
        "TEACHER NOTES:",
        "Answers: any angle between a right angle and a straight angle, with the",
        "arc marked. Tia is not right - once the angle passes a straight angle it",
        "is reflex, not obtuse.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Tia need the",
        "  obtuse-or-straight re-teach again at the start of Session 4.",
    ],
    reflect_criteria=["I can say if an angle is smaller or bigger than a right "
                      "angle.",
                      "I can name an angle as acute, right, obtuse, straight, "
                      "reflex or a revolution.",
                      "I can estimate an angle's name and explain my reasoning."],
    reflect_question="Turn and talk: how do you decide between obtuse and reflex?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how you choose between obtuse and",
        "  reflex.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: look at where the arc is, and whether the angle has passed",
        "a straight angle.",
        "Tomorrow we put the whole week together and solve problems with it.",
    ],
)
