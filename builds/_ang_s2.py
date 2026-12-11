"""
Session 2 - The Right Angle as our Benchmark (Year 3/4, Term 4 Week 1).

Core descriptor: VC2M3M05 - use right angles as a reference to compare angles in
everyday situations. The right-angle template folded from paper is the Level 4
elaboration; it is used here as the tool that makes the Level 3 comparison
possible for everyone.

Floor: VC2M2M05 - a right angle is a quarter turn, which is where Session 1
finished. Ceiling: VC2M5M04 - a right angle is 90 degrees.

This is the hinge session of the week. Everything in Session 3 depends on
students carrying a right angle around in their heads as the thing to compare to.
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, add_shape, capture, textbox,
)
import _ang_vis as V
import _mass_vis as M
from _ang_common import (
    built, hinge, reteach, review_slide, vocab_card, you_do_slide,
)


# ======================================================================================
# Daily Review - reading a thermometer to the nearest marking
# ======================================================================================

def _thermo(value, lo, hi, major, minor):
    def draw(sl, x, y, w, h):
        M.thermometer(sl, x + w * 0.30, y + 0.28, h - 0.75, lo, hi, major,
                      minor=minor, value=value, w=0.34, unit=None, label_size=12)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Reading a Thermometer",
        "Find the labelled marks first, then work out what one small space is "
        "worth. Read to the nearest marking.",
        [
            {"q": "Read it", "a": "20 degrees C", "draw": _thermo(20, 0, 40, 10, 2)},
            {"q": "Read it", "a": "25 degrees C", "draw": _thermo(25, 0, 40, 10, 2)},
            {"q": "Read it", "a": "12 degrees C", "draw": _thermo(12, 0, 30, 10, 5)},
            {"q": "Read it", "a": "34 degrees C", "draw": _thermo(34, 0, 50, 10, 5)},
        ],
        [
            "SAY:",
            "- Daily Review. Reading a thermometer to the nearest marking.",
            "- Find the labelled numbers first. What is the gap between them?",
            "- Now count the small spaces. How much is each one worth?",
            "- Whiteboards up with the temperature and the unit.",
            "",
            "DO:",
            "- Do number 1 together out loud, then let them work 2, 3 and 4.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Numbers 1 and 2 have 5 small spaces between labelled marks, so each",
            "one is worth 2 degrees. Numbers 3 and 4 have 2 small spaces, so each",
            "one is worth 5 degrees. Say that out loud each time.",
            "",
            "WATCH FOR:",
            "- Students counting spaces as 1 each. Point back at the labels.",
        ],
        question_size=19,
        answer_size=20,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, four digits, no renaming
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Four Digits, No Renaming"

FLUENCY_MODEL = dict(
    title="I Do: 8769 - 4325",
    icon_name="teacher",
    headers=["Th", "H", "T", "O"],
    top=["8", "7", "6", "9"],
    bottom=["4", "3", "2", "5"],
    steps=[
        {"ring": 3, "ans": (3, "4"),
         "text": "Ones first. 9 ones take away 5 ones leaves 4 ones."},
        {"ring": 2, "ans": (2, "4"),
         "text": "Tens next. 6 tens take away 2 tens leaves 4 tens."},
        {"ring": 1, "ans": (1, "4"),
         "text": "Hundreds. 7 hundreds take away 3 hundreds leaves 4 hundreds."},
        {"ring": 0, "ans": (0, "4"),
         "text": "Thousands last. 8 thousands take away 4 thousands leaves 4.",
         "flag": "A fourth column, but the same rule. Start at the right."},
    ],
    answer="8769 - 4325 = 4444",
    check="Check: 4444 + 4325 = 8769.",
    note_lines=[
        "SAY:",
        "- Four digits today. One extra column, same routine.",
        "- Thousands, hundreds, tens and ones, all lined up.",
        "- Start at the right. 9 ones take away 5 ones.",
        "- Keep moving left, one column at a time.",
        "",
        "DO:",
        "- Point at each heading as you move left.",
        "",
        "CLICK 1 - the ones column.",
        "CLICK 2 - the tens column.",
        "CLICK 3 - the hundreds column.",
        "CLICK 4 - the thousands column.",
        "CLICK 5 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Still no renaming. That comes tomorrow. Today the win is holding four",
        "columns straight on the page.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 7684 - 3251",
    icon_name="whiteboard",
    headers=["Th", "H", "T", "O"],
    top=["7", "6", "8", "4"],
    bottom=["3", "2", "5", "1"],
    steps=[
        {"ring": 3, "ans": (3, "3"), "text": "4 ones take away 1 one is 3 ones."},
        {"ring": 2, "ans": (2, "3"), "text": "8 tens take away 5 tens is 3 tens."},
        {"ring": 1, "ans": (1, "4"),
         "text": "6 hundreds take away 2 hundreds is 4 hundreds."},
        {"ring": 0, "ans": (0, "4"),
         "text": "7 thousands take away 3 thousands is 4 thousands."},
    ],
    answer="7684 - 3251 = 4433",
    check="Check: 4433 + 3251 = 7684.",
    note_lines=[
        "SAY:",
        "- Your turn. Four columns on your whiteboard.",
        "- Headings first, then line the digits up underneath.",
        "- Boards up when you have all four columns.",
        "",
        "DO:",
        "- 2 minutes. Scan for digits sitting in the wrong column.",
        "",
        "CLICK 1 - the ones column.",
        "CLICK 2 - the tens column.",
        "CLICK 3 - the hundreds column.",
        "CLICK 4 - the thousands column.",
        "CLICK 5 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Answers with only three digits. A column has been skipped.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Four-Digit Subtraction",
    worked=dict(
        headers=["Th", "H", "T", "O"],
        top=["9", "8", "7", "5"],
        bottom=["4", "3", "2", "1"],
        answer=["5", "5", "5", "4"],
        caption="9875 - 4321 = 5554",
        hints=[
            "Ones, then tens, then hundreds, then thousands.",
            "One digit under each heading. No gaps, no drift.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("478 - 235", "243"),
        ("3695 - 1482", "2213"),
        ("5847 - 2314", "3533"),
        ("8976 - 5423", "3553"),
        ("6598 - 3247", "3351"),
        ("9784 - 6431", "3353"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Number 1 has three digits to start you off.",
        "- Copy the four-column set-out from the worked example.",
        "",
        "DO:",
        "- 6 to 8 minutes. Check the column headings are written.",
        "- Reveal the answers one at a time and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Still no renaming anywhere in this set.",
    ],
    footer="Four columns: Th, H, T, O. Start at the right.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    frames = [((0.95, 2.35), (3.55, 4.15), "a book"),
              ((4.90, 2.35), (7.30, 4.15), "a window"),
              ((8.65, 2.35), (12.35, 4.15), "the whiteboard")]

    def draw(sl):
        steps = []
        for (x1, y1), (x2, y2), label in frames:
            steps.append(capture(sl, lambda x1=x1, y1=y1, x2=x2, y2=y2,
                                 label=label: V.polygon_shapes(V.polygon_angles(
                sl, [(x1, y1), (x2, y1), (x2, y2), (x1, y2)],
                marked={0: "", 1: "", 2: "", 3: ""}, label=label, arc_r=0.30))))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.20, 10.10,
            "Every one of those square corners is a RIGHT ANGLE.", size=22,
            h=0.70)))
        return steps

    return built(
        prs, "Find the Square Corners", "turntalk", draw,
        [
            "SAY:",
            "- Look at the corner of your book. It is a square corner.",
            "- Point to another square corner somewhere in this room.",
            "- Turn and tell your partner what you found.",
            "- Let's mark three of them together.",
            "",
            "DO:",
            "- Hold up a real book and run your finger into each corner.",
            "- Point at a window and at the whiteboard as they appear.",
            "",
            "CLICK 1 - the corners of a book.",
            "CLICK 2 - the corners of a window.",
            "CLICK 3 - the corners of the whiteboard.",
            "CLICK 4 - the name we give a square corner.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember the words square corner from earlier years.",
            "If right angle feels new, that is okay - we build it today.",
        ],
        prompt="Where can you see a square corner in this room?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_right_angle(sl, cx, top, cw, ch):
    V.angle_figure(sl, cx - 0.70, top + ch * 0.76, 1.45, 0, 90, square=True)


def mini_perpendicular(sl, cx, top, cw, ch):
    cy = top + ch * 0.50
    for x1, y1, x2, y2 in ((cx - 1.20, cy, cx + 1.20, cy),
                           (cx, cy - 0.95, cx, cy + 0.95)):
        line = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2),
                                       Inches(y2))
        line.line.color.rgb = V.ARM
        line.line.width = Pt(4.0)
    V.right_angle_square(sl, cx, cy, 0, size=0.32)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Right angle. The little red square is how we mark one.",
    "- Perpendicular. Two lines that cross and make a right angle.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Have students make a right angle with two fingers.",
    "",
    "TEACHER NOTES:",
    "Perpendicular is a long word. Clap the syllables: per-pen-dic-u-lar.",
]


def vocab_right_angle(prs):
    def example(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.90, y + 2.30, 1.85, 0, 90, square=True)
        textbox(sl, x + 0.55, y + 2.42, 2.30, 0.36, "quarter turn", size=15,
                bold=True, color=CHALK)

    def nonexample(sl, x, y, w, h):
        V.angle_figure(sl, x + 0.90, y + 2.30, 1.85, 8, 55)
        textbox(sl, x + 2.90, y + 1.70, 2.10, 0.70,
                "less than a quarter turn", size=15, bold=True, color=RED)

    return vocab_card(
        prs, "Right angle",
        "A right angle is a quarter turn. It makes a square corner, and we mark "
        "it with a small square.",
        ["A quarter turn from one arm to the other.",
         "The red square is how we show it is a right angle."],
        ["This angle is smaller than a quarter turn.",
         "It does not make a square corner, so it is not a right angle."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A right angle is a quarter turn. Remember our dials from yesterday?",
            "- It makes a square corner, like the corner of your book.",
            "- We mark it with a small square in the corner.",
            "- Now the non-example. Is that a quarter turn? Why not?",
            "",
            "DO:",
            "- Hold two fingers at a right angle, then close them a little.",
            "- Ask: is that still a right angle?",
            "",
            "TEACHER NOTES:",
            "Link back to Session 1 explicitly. Right angle and quarter turn are",
            "the same amount of turn with two different names.",
        ],
    )


def vocab_perpendicular(prs):
    def example(sl, x, y, w, h):
        cx, cy = x + 2.60, y + 1.35
        for x1, y1, x2, y2 in ((cx - 1.35, cy, cx + 1.35, cy),
                               (cx, cy - 1.00, cx, cy + 1.00)):
            line = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2),
                                           Inches(y2))
            line.line.color.rgb = V.ARM
            line.line.width = Pt(4.0)
        V.right_angle_square(sl, cx, cy, 0, size=0.34)
        textbox(sl, x + 0.30, y + 2.10, 4.60, 0.36, "they meet at a right angle",
                size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        cx, cy = x + 2.60, y + 1.35
        line = sl.shapes.add_connector(1, Inches(cx - 1.35), Inches(cy),
                                       Inches(cx + 1.35), Inches(cy))
        line.line.color.rgb = V.ARM
        line.line.width = Pt(4.0)
        ax, ay = V.point(cx, cy, 1.15, 55)
        bx, by = V.point(cx, cy, 1.15, 235)
        slant = sl.shapes.add_connector(1, Inches(ax), Inches(ay), Inches(bx),
                                        Inches(by))
        slant.line.color.rgb = V.ARM
        slant.line.width = Pt(4.0)
        V.arc_marker(sl, cx, cy, 0.42, 0, 55)
        textbox(sl, x + 0.30, y + 2.10, 4.60, 0.36, "they meet at a slant",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Perpendicular",
        "Two lines are perpendicular when they meet or cross at a right angle.",
        ["The two lines cross and make a square corner.",
         "The corner of a page and the frame of a window are perpendicular."],
        ["These two lines cross, but not at a right angle.",
         "A slanted crossing is not perpendicular."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Perpendicular. Say it with me. Per-pen-dic-u-lar.",
            "- Two lines are perpendicular when they meet at a right angle.",
            "- Look at the example. Square corner, so they are perpendicular.",
            "- Now the non-example. They cross, but look at the corner.",
            "",
            "DO:",
            "- Cross two rulers at a right angle, then tilt one and ask again.",
            "",
            "TEACHER NOTES:",
            "Crossing is not enough. It is the right angle that makes it",
            "perpendicular.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def sheet(sl, x, y, w, h, folds=0, label=None):
        made = []
        paper = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
        paper.fill.solid()
        paper.fill.fore_color.rgb = V.KRAFT
        paper.line.color.rgb = CHALK
        paper.line.width = Pt(1.5)
        made.append(paper)
        if folds >= 1:
            fold = sl.shapes.add_connector(1, Inches(x), Inches(y + h / 2.0),
                                           Inches(x + w), Inches(y + h / 2.0))
            fold.line.color.rgb = RED
            fold.line.width = Pt(2.0)
            made.append(fold)
        if folds >= 2:
            fold = sl.shapes.add_connector(1, Inches(x + w / 2.0), Inches(y),
                                           Inches(x + w / 2.0), Inches(y + h))
            fold.line.color.rgb = RED
            fold.line.width = Pt(2.0)
            made.append(fold)
        if label:
            made.append(textbox(sl, x - 0.45, y + h + 0.14, w + 0.90, 0.38, label,
                                size=16, bold=True, color=CHALK,
                                align=PP_ALIGN.CENTER))
        return made

    def draw(sl):
        return [
            capture(sl, lambda: sheet(sl, 0.95, 2.60, 1.90, 1.90,
                                      label="1. a square of paper")),
            capture(sl, lambda: sheet(sl, 3.70, 2.60, 1.90, 1.90, folds=1,
                                      label="2. fold it in half")),
            capture(sl, lambda: sheet(sl, 6.45, 2.60, 1.90, 1.90, folds=2,
                                      label="3. fold it in half again")),
            capture(sl, lambda: V.right_angle_tester(
                sl, 9.60, 2.60, 1.90,
                label="4. this corner is a right angle")),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.55, 10.10,
                "Your tester is a quarter turn. Keep it in your maths book.",
                size=21, h=0.70)),
        ]

    return built(
        prs, "Make a Right-Angle Tester", "materials", draw,
        [
            "SAY:",
            "- Everyone take one square of paper.",
            "- Fold it in half. Press the fold flat.",
            "- Fold it in half again, the other way. Press it flat.",
            "- Open your hand. Look at the corner where the two folds meet.",
            "- That corner is a right angle. You just made a tester.",
            "",
            "DO:",
            "- Do each fold with the class, one click at a time.",
            "- Check every student's corner before you move on.",
            "- Write names on the testers and store them in maths books.",
            "",
            "CLICK 1 - the square of paper.",
            "CLICK 2 - the first fold.",
            "CLICK 3 - the second fold.",
            "CLICK 4 - the right-angle corner.",
            "CLICK 5 - what the tester is for.",
            "",
            "TEACHER NOTES:",
            "Any rectangle works, but a square makes the corner easiest to see.",
            "The tester is used again in Sessions 3 and 4 - do not lose them.",
        ],
        prompt="Fold a square of paper twice and you have made a right angle.",
    )


def i_do_2(prs):
    cases = [(2.55, 15, 52, "smaller than a right angle"),
             (6.65, 12, 90, "the same as a right angle"),
             (10.75, 12, 128, "bigger than a right angle")]

    def draw(sl):
        steps = []
        for x, base, size, verdict in cases:
            V.angle_figure(sl, x, 4.20, 1.45, base, size, square=(size == 90))
        for index, (x, base, size, verdict) in enumerate(cases):
            steps.append(capture(sl, lambda x=x, base=base, size=size,
                                 verdict=verdict: V.tester_on_angle(
                sl, x, 4.20, 1.45, base, size, verdict=verdict,
                verdict_y=4.72)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.55, 10.10,
            "Line the tester's corner up with the vertex, then look.", size=21,
            h=0.70)))
        return steps

    return built(
        prs, "Using the Tester: Smaller, the Same or Bigger", "teacher", draw,
        [
            "SAY:",
            "- Three angles. I am going to lay my tester into each one.",
            "- Corner of the tester goes exactly on the vertex. Watch.",
            "- The first angle fits inside the tester, so it is smaller.",
            "- The second one matches the tester exactly. That is a right angle.",
            "- The third one is wider than the tester, so it is bigger.",
            "",
            "DO:",
            "- Hold your own paper tester up against the screen as you click.",
            "- Have the class hold their testers up at the same time.",
            "",
            "CLICK 1 - the tester on the first angle.",
            "CLICK 2 - the tester on the second angle.",
            "CLICK 3 - the tester on the third angle.",
            "CLICK 4 - how to line the tester up.",
            "",
            "TEACHER NOTES:",
            "Corner on the vertex, one edge along one arm. If the tester's other",
            "edge lands inside the angle, the angle is bigger than a right angle.",
        ],
        prompt="Corner of the tester on the vertex. Now compare.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", 20, 62), ("B", 40, 90), ("C", 10, 118), ("D", 30, 48)]

    def draw(sl):
        for index, (letter, base, size) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.05, 2.65, 2.20, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.10, 2.10, 0.60, 0.42, letter, size=22, bold=True,
                    color=V.BLUE)
            V.angle_figure(sl, x + 0.62, 3.95, 1.15, base, size)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2.85 + 1.325, 3.15, 2.75, 2.32, color=GREEN)]
                + V.answer_banner(sl, 0.80, 4.42, 5.55, "B is the right angle.",
                                  size=22, h=0.66))),
            capture(sl, lambda: (
                V.tester_on_angle(sl, 0.80 + 2.85 + 0.62, 3.95, 1.15, 40, 90,
                                  tester=0.95)
                + [textbox(sl, 6.55, 4.46, 6.15, 0.60,
                           "The tester fits B exactly, even though B is tilted.",
                           size=18, bold=True, color=CHALK,
                           anchor=MSO_ANCHOR.MIDDLE)])),
        ]

    return hinge(
        prs, "Which one is a right angle?",
        "Use your paper tester on the screen if it helps. Show me A, B, C or D.",
        draw,
        "A right angle has to sit flat",
        "Students who pick nothing, or who pick A because it looks tidiest, are "
        "looking for an upright L shape. A right angle is still a right angle "
        "when it is tilted - the turn has not changed, only the direction the "
        "arms point.",
        [
            "SAY:",
            "- Four angles. Only one is a right angle.",
            "- Hold your tester up to the screen if that helps you decide.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the tester laid on B.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        for index, base in enumerate((0, 45, 90, 200)):
            x = 1.90 + index * 3.05
            V.angle_figure(sl, x, 4.00, 1.20, base, 90, square=True)
            textbox(sl, x - 1.40, 5.42, 2.80, 0.38, "still a right angle", size=16,
                    bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.95, 11.60, 0.90,
                ["All four are the same angle. Only the direction has changed.",
                 "Turn your tester around and it still fits every one."],
                size=19, color=BLACK, space_after=6)

    return reteach(
        prs, "A Tilted Right Angle",
        "Turning an angle round does not change how big it is.",
        draw,
        [
            "SAY:",
            "- Here is the same right angle four times, pointing four ways.",
            "- Put your tester on the first one. Does it fit?",
            "- Now turn your tester and try the second one.",
            "- The turn has not changed. Only the direction the arms point.",
            "",
            "DO:",
            "- Have every student physically rotate their paper tester.",
            "- Draw one right angle on the board and rotate the board or paper.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    tiles = [("A", 10, 40), ("B", 25, 90), ("C", 5, 135),
             ("D", 60, 90), ("E", 15, 25), ("F", 20, 155)]

    def draw(sl):
        for index, (letter, base, size) in enumerate(tiles):
            V.angle_tile(sl, 0.70 + index * 2.03, 1.95, 1.85, 1.75, base, size,
                         title=letter, title_size=15, tint=V.PALE_BLUE,
                         edge=V.BLUE)

        boxes = [("Smaller than a right angle", 0.70),
                 ("The same as a right angle", 4.95),
                 ("Bigger than a right angle", 9.20)]
        for title, x in boxes:
            V.sort_box(sl, x, 3.90, 3.45, 1.45, title, title_size=15)

        answers = ["A  and  E", "B  and  D", "C  and  F"]
        steps = []
        for index, (title, x) in enumerate(boxes):
            steps.append(capture(sl, lambda x=x, text=answers[index]: textbox(
                sl, x + 0.10, 4.55, 3.25, 0.62, text, size=24, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.60, 10.10,
            "Two of the six are right angles - and one of them is tilted.",
            size=21, h=0.70)))
        return steps

    return built(
        prs, "We Do: Sorting Angles Against a Right Angle", "turntalk", draw,
        [
            "SAY:",
            "- Six angles at the top, three boxes underneath.",
            "- Take angle A. Hold your tester up. Where does it go?",
            "- Turn and talk with your partner before we fill each box.",
            "- Careful with D. Look at the corner, not which way it points.",
            "",
            "DO:",
            "- Work through the six together, one box at a time.",
            "- Have students hold up their testers against the screen.",
            "",
            "CLICK 1 - the angles smaller than a right angle.",
            "CLICK 2 - the angles that are right angles.",
            "CLICK 3 - the angles bigger than a right angle.",
            "CLICK 4 - the point to notice.",
            "",
            "TEACHER NOTES:",
            "D is the tilted right angle. If nobody spots it, go back to the",
            "re-teach slide before the second hinge.",
        ],
        prompt="Use your tester on each angle. Which box does it belong in?",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        V.panel(sl, 1.30, 2.05, 4.60, 2.20, fill=V.PALE_BLUE, line=V.BLUE)
        textbox(sl, 1.42, 2.10, 0.60, 0.42, "A", size=22, bold=True, color=V.BLUE)
        V.door_swing(sl, 2.00, 2.30, 3.10, 1.80, 52)

        V.panel(sl, 6.60, 2.05, 4.60, 2.20, fill=V.PALE_BLUE, line=V.BLUE)
        textbox(sl, 6.72, 2.10, 0.60, 0.42, "B", size=22, bold=True, color=V.BLUE)
        V.door_swing(sl, 7.30, 2.30, 3.10, 1.80, 118)

        return [
            capture(sl, lambda: V.answer_banner(
                sl, 1.30, 4.42, 9.90,
                "B - door B has opened past a right angle.", size=22, h=0.66)),
            capture(sl, lambda: (
                V.tester_on_angle(sl, 2.15, 4.10, 1.60, 0, 52, tester=1.00)
                + V.tester_on_angle(sl, 7.45, 4.10, 1.60, 0, 118, tester=1.00))),
        ]

    return hinge(
        prs, "Which door is past a right angle?",
        "Both doors are part way open. Write A or B on your whiteboard.",
        draw,
        "Judging the door, not the opening",
        "Students who choose A are looking at how far the door has travelled "
        "across the picture rather than the angle at the hinge. Put the tester "
        "corner on the hinge and the answer is obvious: A fits inside the "
        "tester, B does not.",
        [
            "SAY:",
            "- Two doors, both opened part way.",
            "- Which one has opened more than a right angle?",
            "- Look at the hinge, not the end of the door.",
            "- Write A or B. Boards up.",
            "",
            "DO:",
            "- Open the real classroom door to each amount while they decide.",
            "",
            "CLICK 1 - the answer.",
            "CLICK 2 - the tester on each hinge.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        for index, (opening, verdict) in enumerate(
                ((38, "smaller"), (90, "the same"), (135, "bigger"))):
            x = 1.10 + index * 4.05
            V.door_swing(sl, x, 2.35, 3.30, 2.05, opening)
            V.tester_on_angle(sl, x + 0.15, 4.40, 1.90, 0, opening, tester=1.05)
            textbox(sl, x - 0.35, 4.90, 4.00, 0.42,
                    "%s than a right angle" % verdict if verdict != "the same"
                    else "the same as a right angle",
                    size=17, bold=True, color=V.RIGHT_MARK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.55, 11.60, 0.90,
                ["The angle is at the hinge, where the two edges meet.",
                 "Put the tester corner on the hinge every time."],
                size=19, color=BLACK, space_after=6)

    return reteach(
        prs, "The Angle is at the Hinge",
        "Look at the corner where the door meets the wall.",
        draw,
        [
            "SAY:",
            "- Same door, opened three different amounts.",
            "- Put your finger on the hinge. That is where the angle is.",
            "- Tester corner goes on the hinge, every time.",
            "",
            "DO:",
            "- Take the class to the real door. Open it to each amount.",
            "- Have a student hold their tester at the hinge each time.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    V.angle_figure(sl, px + 1.30, py + 1.70, 1.35, 12, 122)
    V.tester_on_angle(sl, px + 1.30, py + 1.70, 1.35, 12, 122, tester=0.95)
    textbox(sl, px + 2.85, py + 0.32, 2.05, 1.60,
            ["Step 1: corner on the vertex.",
             "Step 2: one edge along an arm.",
             "Step 3: the angle is wider than the tester."],
            size=14, color=BLACK, space_after=6)
    textbox(sl, px + 0.22, py + 2.10, 4.60, 0.46,
            "Answer: bigger than a right angle", size=20, bold=True, color=GREEN,
            align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 2.62, 4.60, 0.76,
            ["Write: smaller / the same / bigger.",
             "Sketch the angle and mark the right angle if there is one."],
            size=14, color=CHALK, align=PP_ALIGN.CENTER, space_after=3)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        made = []
        for index, (base, size) in enumerate(((10, 45), (30, 90), (5, 130),
                                              (55, 90))):
            made += V.tile_shapes(V.angle_tile(
                sl, x + 0.06 + index * 1.62, y, 1.50, h - 0.06, base, size,
                title="(%s)" % "abcd"[index], title_size=15, shade=True))
        return made

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) Find 3 right angles in this room. Sketch each one "
                         "and name the object.",
                         "(f) Find 2 angles smaller than a right angle. Sketch "
                         "and label them.",
                         "(g) Find 2 angles bigger than a right angle. Sketch "
                         "and label them."],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Comparing to a Right Angle",
        ["Corner on the vertex", "Edge along an arm", "Smaller, same or bigger"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1",
             "blurb": "Smaller, the same, or bigger?", "draw": mild},
            {"tier": "warm", "label": "Part 2", "blurb": "Hunt in this room",
             "draw": warm},
        ],
        "Use your paper tester. Sketch each angle you find.",
        [
            "SAY:",
            "- Your turn, in your grid book, with your paper tester.",
            "- Part 1: four angles on the screen. Write smaller, the same or",
            "  bigger for each one.",
            "- Part 2 gets you out of your seat. Sketch what you find.",
            "",
            "DO:",
            "- 10 minutes across both Your Turn slides.",
            "- Set a boundary for the angle hunt before they stand up.",
            "- Print the Enabling Scaffold for anyone who needs the tester drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) smaller, (b) the same, (c) bigger,",
            "(d) the same - (d) is tilted, and it is the one to check.",
            "",
            "WATCH FOR:",
            "- Students who put the tester's edge on the vertex instead of the",
            "  corner. Their answers will all be wrong the same way.",
        ],
    )


def _worked_2(sl, px, py):
    textbox(sl, px + 0.22, py + 0.02, 4.60, 0.40,
            "New move: a right angle is 90 degrees.", size=17, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.protractor(sl, px + 2.50, py + 1.86, 1.20, arm=90, reading="90 degrees")
    textbox(sl, px + 0.22, py + 2.84, 4.60, 0.62,
            ["Middle of the protractor on the vertex.",
             "One arm on zero, then read the other arm."],
            size=14, color=BLACK, align=PP_ALIGN.CENTER, space_after=3)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        made = [textbox(sl, x, y, w, 0.34,
                        "(h) Copy each shape and mark every right angle you find.",
                        size=16, color=BLACK)]
        top = y + 0.44
        made += V.polygon_angles(sl, [(x + 0.30, top), (x + 1.75, top),
                                      (x + 1.75, top + 0.55),
                                      (x + 2.75, top + 0.55),
                                      (x + 2.75, top + 1.30),
                                      (x + 0.30, top + 1.30)],
                                 label="L shape")["shape"]
        made += V.polygon_angles(sl, [(x + 3.35, top + 0.10), (x + 4.70, top + 0.10),
                                      (x + 4.70, top + 1.30),
                                      (x + 3.35, top + 1.30)],
                                 label="rectangle")["shape"]
        made += V.polygon_angles(sl, [(x + 5.15, top + 1.30), (x + 6.45, top + 1.30),
                                      (x + 5.15, top + 0.10)],
                                 label="triangle")["shape"]
        return made

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(i) Estimate a half-open door, a book corner and open "
                         "scissors in degrees. Check with a protractor.",
                         "(j) Use a ruler and protractor to construct a 90 degree "
                         "angle and a 45 degree angle. Label each one.",
                         "(k) Ari says every four-sided shape has four right "
                         "angles. Draw a shape that proves Ari wrong."],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Right Angles in Shapes",
        ["Test every corner", "Mark the right angles", "Then estimate in degrees"],
        "New move - measuring in degrees", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Right angles in shapes",
             "draw": warm, "h": 2.76},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: degrees and the protractor", "draw": spicy,
             "size": 16, "h": 2.36},
        ],
        "Copy each shape, then mark its right angles.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- Part 3: copy each shape and mark every right angle with a square.",
            "- The tip box teaches the new move for the Extension: degrees.",
            "",
            "DO:",
            "- Protractors out only for the students on the Extension.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: the rectangle has 4 right angles, the triangle has 1,",
            "the L shape has 5 right angles and one reflex corner.",
            "Extension: (i) a book corner is 90 degrees; accept any sensible",
            "estimate for the door and scissors that is checked with a protractor.",
            "(k) any four-sided shape that is not a rectangle or square, for",
            "example a kite or a trapezium.",
            "",
            "WATCH FOR:",
            "- Students marking the L shape's inside corner as a right angle. It",
            "  is bigger than a right angle - hand them their tester.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Angles: The Right Angle as our Benchmark",
    header_notes=[
        "SAY:",
        "- Yesterday we learned an angle is an amount of turn.",
        "- Today we meet the one turn we measure everything else against.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 1, Session 2 of 4. This is the hinge session of the week.",
        "Everything in Session 3 depends on students carrying a right angle",
        "around in their heads as the thing to compare to.",
        "You need one square of paper per student for the right-angle tester.",
        "Keep the testers in maths books - they are used again in Sessions 3",
        "and 4.",
    ],
    review_focus="Reading a Thermometer to the Nearest Marking",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Reading a thermometer.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the measurement work earlier in the year. Keep it",
        "brisk. The skill being recalled is working out what one small space is",
        "worth before reading the level.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Find the Square Corners",
    launch_materials="One square of paper per student, plus a book and a ruler",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes, and then a square of paper.",
        "",
        "DO:",
        "- Cut or fold one square of paper per student before the lesson.",
        "- Have a book and a ruler on the front bench.",
    ],
    launch=launch,
    intention="We are learning to use a right angle to compare other angles.",
    criteria=["I can find right angles on everyday objects around the room.",
              "I can use my tester to say if an angle is smaller than, the same "
              "as or bigger than a right angle.",
              "I can explain that a right angle and a quarter turn are the same."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is spotting square",
        "corners. The third links today back to Session 1 and is what the",
        "vocabulary slide sets up.",
    ],
    word_a="Right angle",
    word_b="Perpendicular",
    mini_a=mini_right_angle,
    mini_b=mini_perpendicular,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_right_angle,
    vocab_b=vocab_perpendicular,
    explore_title="Comparing Angles to a Right Angle",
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
        "  need the tester already drawn on the page. Click the link to open it.",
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
    exit_questions=("Sketch a right angle. Now sketch one that is smaller than a "
                    "right angle.",
                    "Kai says a tilted corner cannot be a right angle. Is Kai "
                    "right? Explain."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=17,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. The second one needs a reason.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Testers stay on the desk - they can use them.",
        "",
        "TEACHER NOTES:",
        "Answers: any square corner with the small square marked, then any",
        "narrower angle. Kai is wrong - turning an angle round does not change",
        "how big it is.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Kai need",
        "  the tilted right angle again at the start of Session 3.",
    ],
    reflect_criteria=["I can find right angles on everyday objects.",
                      "I can use my tester to compare an angle to a right angle.",
                      "I can explain that a right angle and a quarter turn are "
                      "the same."],
    reflect_question="Turn and talk: where is the angle on an open door?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner where the angle is on an open door.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: at the hinge, where the door meets the wall.",
        "Tomorrow we give those angles their proper names.",
    ],
)
