"""
Session 4 - Algebra All Together: Review and Apply (Year 3/4, Term 4 Week 3).

No new concept. The explicit teaching revisits the moves the week's hinges
predict students wobble on:

    - the box as the whole in a take-away story (Session 1, box - 17 = 26)
    - the balance read as "the answer is" (Session 3, 9 + 7 = 8 + box)
    - undoing with the opposite operation, not the same one (Session 2)

The core activity is application: worded and open-ended problems where
students first decide whether the box is a part, a total, or one side of a
balance, then choose how to undo it.

Core: VC2M3A01, VC2M3A03, VC2M4A01, VC2M4A02. Floor: VC2M2A02, VC2M2A03 (Mild
and the re-teaches). Ceiling: VC2M5A01, VC2M5A02 (Extension: multi-step
problems, 4 x 9 = 6 x box, writing a story for a division equation).

Daily Review (as briefed): time - read time to the minute on analogue and
digital clocks. Fluency (as briefed): multiples of 6 and 7.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, \
    clock_face, digital_box, textbox
import _pv_vis as PV
import _algb_vis as AL
import _algb_kit as K
from _algb_common import hinge, reteach, review_slide, vocab_card, \
    you_do_extension, you_do_parts

BOX = K.BOX
DIV = "÷"
TIMES = "×"


def t(text):
    return text.replace(" x ", " %s " % TIMES).replace(" / ", " %s " % DIV)


# ======================================================================================
# Daily Review - time to the minute
# ======================================================================================

def _clock(hour, minute):
    def draw(sl, x, y, w, h):
        r = min(w / 2.0 - 0.12, 1.12)
        clock_face(sl, x + w / 2.0, y + h * 0.46, r, hour=hour, minute=minute,
                   marks="minutes")
    return draw


def _digital(text):
    def draw(sl, x, y, w, h):
        digital_box(sl, x + 0.25, y + h * 0.30, w - 0.50, 1.00, text, size=40)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Time to the Minute",
        "Write each time on your whiteboard. Count the minutes in fives, then "
        "ones.",
        [
            {"q": "What time is it?", "a": "4:37", "draw": _clock(4, 37)},
            {"q": "What time is it?", "a": "9:52 (8 minutes to 10)",
             "draw": _clock(9, 52)},
            {"q": "Say it in words.", "a": "14 minutes past 6",
             "draw": _digital("6:14")},
            {"q": "What time is it?", "a": "11:08", "draw": _clock(11, 8)},
        ],
        [
            "SAY:",
            "- Daily Review. Time to the minute.",
            "- Short hand first: which hour has it passed?",
            "- Long hand: count by fives to the last number, then by ones.",
            "",
            "DO:",
            "- About 30 seconds each. Write it... Chin it... Show me.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval from the time unit. Number 2: the hour hand is",
            "nearly at 10, but it has not passed it, so it is still 9.",
            "",
            "WATCH FOR:",
            "- 10:52 on number 2. Ask which number the short hand has passed.",
        ],
        question_size=17,
        answer_size=17,
        columns=4,
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 6 and 7
# ======================================================================================

FLUENCY_FOCUS = "Multiples of 6 and 7"

FLUENCY_MODEL = dict(
    title="I Do: Multiples of 7 Past 70",
    icon_name="teacher",
    prompt="Start at 42. Add 7 every time. Watch the ones digit.",
    items=[42, 49, 56, 63, 70, 77, 84, 91],
    step_text="+7",
    steps=[
        {"show": [2], "flag": 2,
         "text": "49 + 7: 9 + 7 is 16 ones. Rename 10 ones as 1 ten: 56."},
        {"show": [3, 4], "flag": [3, 4],
         "text": "56 + 7 is 13 ones: rename, 63. 63 + 7 is 10 ones: rename, 70."},
        {"show": [5, 6], "flag": 6,
         "text": "77, then 84. 7 + 7 is 14 ones. Rename: 84."},
        {"show": [7], "flag": 7,
         "text": "84 + 7: 4 + 7 is 11 ones. Rename again: 91."},
    ],
    rule=t("Pattern rule: add 7. 7 x 10 = 70, and one more 7 makes 77."),
    note_lines=[
        "SAY:",
        "- Multiples of 7, starting at 42. Add 7 each time.",
        "- 49 add 7. 9 ones and 7 ones is 16 ones.",
        "- 10 of those ones become 1 ten, so we write 56.",
        "- Keep going past 70. Almost every jump renames.",
        "",
        "DO:",
        "- Choral count back from 91 to 42 when it is all on screen.",
        "",
        "CLICK 1 - 56, with the rename flagged.",
        "CLICK 2 - 63 and 70, with both renames flagged.",
        "CLICK 3 - 77 and 84, with the rename flagged.",
        "CLICK 4 - 91, with the rename flagged.",
        "CLICK 5 - the pattern rule.",
        "",
        "TEACHER NOTES:",
        "7 x 13 = 91 is beyond the tables. It is 7 x 10 + 7 x 3 = 70 + 21.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 6, Counting Back",
    icon_name="whiteboard",
    prompt="Count back in 6s. Write the missing numbers on your whiteboard.",
    items=[60, 54, None, 42, None, 30, None, 18, None, 6],
    step_text="-6",
    steps=[
        {"fill": [(2, "48")], "flag": [1, 2], "flag_text": "1 ten = 10 ones",
         "text": "60 - 6: rename 1 ten, 54. 54 - 6: 4 ones not enough, rename: 48."},
        {"fill": [(4, "36")], "flag": 4, "flag_text": "1 ten = 10 ones",
         "text": "48 - 6 = 42, no rename. 42 - 6: rename 1 ten, 36."},
        {"fill": [(6, "24")], "flag": [6, 7], "flag_text": "1 ten = 10 ones",
         "text": "36 - 6 = 30. 30 - 6: rename, 24. 24 - 6: rename, 18."},
        {"fill": [(8, "12")], "flag": 9, "flag_text": "1 ten = 10 ones",
         "text": "18 - 6 = 12, no rename. 12 - 6: rename 1 ten, 6."},
    ],
    rule="Pattern rule: take away 6. Counting back renames 1 ten as 10 ones.",
    note_lines=[
        "SAY:",
        "- Your turn. Count back in 6s from 60. Four missing numbers.",
        "- When the ones are not enough, rename 1 ten as 10 ones.",
        "- Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 2 minutes. Scan the boards before each click.",
        "",
        "CLICK 1 - 48, with the renames into 54 and 48 flagged.",
        "CLICK 2 - 36, with the rename flagged.",
        "CLICK 3 - 24, with the renames into 24 and 18 flagged.",
        "CLICK 4 - 12, and the rename into 6 flagged.",
        "CLICK 5 - the pattern rule.",
        "",
        "WATCH FOR:",
        "- 52 for 54 - 6: the smaller digit taken from the bigger one (6 - 4).",
        "  Rename 1 ten as 10 ones first: 14 - 6 = 8.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 6 and 7",
    worked=dict(
        items=[77, 84, None, 98, None, 112],
        step_text="+7",
        answers={2: "91", 4: "105"},
        caption="Rule: add 7",
        hints=[
            "First, find the jump between two numbers.",
            "Next, add the same jump each time.",
            "Then, rename when the ones go past 9.",
            "Going down? Rename 1 ten as 10 ones.",
        ],
    ),
    questions=[
        ("12, 18, 24, __, __", "30, 36"),
        ("21, 28, 35, __, __", "42, 49"),
        ("42, 48, __, 60, __", "54, 66"),
        ("49, __, 63, __, 77", "56, 70"),
        ("54, 48, 42, __, __", "36, 30"),
        ("84, 77, __, __, 56", "70, 63"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six sequences, each a little harder.",
        "- Find the jump first. Numbers 5 and 6 go down.",
        "",
        "DO:",
        "- 5 minutes. Numbers 5 and 6 are if time.",
        "- Reveal the answers one at a time and have students tick.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 3 goes past 60: 60 + 6 = 66. Number 6 counts back in 7s; three",
        "of the four jumps cross a ten (77 - 7 = 70 does not).",
    ],
)


# ======================================================================================
# Launch - which tool for which box?
# ======================================================================================

LAUNCH_CARDS = [
    (BOX + " + 18 = 45", "The box is a part.", "Undo: 45 - 18"),
    (t("6 x " + BOX + " = 48"), "The box is a group.", t("Undo: 48 / 6")),
    ("9 + 7 = " + BOX + " + 8", "There is a balance.", "Make both sides 16"),
]


def launch(prs):
    def draw(sl):
        steps = []
        for index, (sentence, kind, move) in enumerate(LAUNCH_CARDS):
            x = 0.80 + index * 4.05
            PV.panel(sl, x, 2.15, 3.80, 3.05, fill=PV.PALE_BLUE, line=BLUE,
                     line_w=1.25)
            textbox(sl, x, 2.35, 3.80, 0.80, sentence, size=30, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda x=x, kind=kind, move=move: [
                textbox(sl, x + 0.15, 3.45, 3.50, 0.55, kind, size=20, bold=True,
                        color=ORANGE, align=PP_ALIGN.CENTER),
                textbox(sl, x + 0.15, 4.15, 3.50, 0.55, move, size=22, bold=True,
                        color=GREEN, align=PP_ALIGN.CENTER)]))
        steps.append(capture(sl, lambda: PV.rule_banner(
            sl, 0.80, 5.60, 11.90,
            "First ask: is the box a part, a group, or on a balance?", size=22,
            h=0.72)))
        return steps

    return K.reveal_slide(
        prs, "Which Tool Do I Need?", "materials", draw,
        [
            "SAY:",
            "- Three missing numbers. Each one needs a different tool.",
            "- ASK: Card 1. Is the box a part or the whole? Turn and tell.",
            "- The box is a part. We undo adding 18 by taking it away.",
            "- Card 2: the box is a group. Undo times with divide.",
            "- Card 3: there is a number on both sides - balance it.",
        ],
        ["card 1: undo the add.",
         "card 2: undo the times.",
         "card 3: balance both sides.",
         "the question to ask first."],
        [
            "DO:",
            "- Leave this slide up a moment. It is the plan for today's lesson.",
            "",
            "TEACHER NOTES:",
            "Answers: 27, 8, 8. The cards come from Sessions 1, 2 and 3.",
        ],
        prompt="This week we learnt three tools. Which one fits each box?",
    )


# ======================================================================================
# Vocabulary - unknown, strategy
# ======================================================================================

def mini_unknown(sl, cx, top, cw, ch):
    K.equation(sl, cx - 2.00, top + 0.55, ["27", "+", None, "=", "63"], size=30,
               box_w=0.85, h=0.80, centre_w=4.00)
    textbox(sl, cx - 2.00, top + 1.75, 4.00, 0.50, "the box is unknown", size=19,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_strategy(sl, cx, top, cw, ch):
    for index, word in enumerate(("undo it", "use the family", "balance it")):
        PV.rule_banner(sl, cx - 1.45, top + 0.30 + index * 0.66, 2.90, word,
                       size=17, h=0.52, colour=(ORANGE, BLUE, GREEN)[index])


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Unknown. A number we do not know yet. We show it with a box.",
    "- Strategy. A way to solve a problem.",
    "",
    "DO:",
    "- Everyone, together, on three: unknown. Then: strategy.",
    "",
    "TEACHER NOTES:",
    "The three strategy chips are the week: undo it (Sessions 1 and 2), use",
    "the fact family (Sessions 1 and 2) and balance it (Session 3).",
]


def vocab_unknown(prs):
    def example(sl, x, y, w, h):
        eq = K.equation(sl, x, y + 0.40, [None, "+", "5", "=", "12"], size=36,
                        box_w=1.05, h=0.90, centre_w=w)
        K.fill(sl, eq["slots"][0], "7", size=34)
        textbox(sl, x + 0.20, y + 1.70, 4.90, 0.50, "The unknown is 7.", size=19,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        K.equation(sl, x, y + 0.40, ["12", "+", "5", "=", "17"], size=36,
                   centre_w=w, color=RED)
        textbox(sl, x + 0.20, y + 1.70, 4.90, 0.50, "Nothing is missing.", size=19,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Unknown",
        "An unknown is a number we do not know yet. We show it with a box.",
        [BOX + " + 5 = 12. The box is unknown.", "Undo it: 12 - 5 = 7."],
        ["12 + 5 = 17.", "Every number is known - there is no unknown."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An unknown is a number we do not know yet. The box shows it.",
            "- Something add 5 is 12. Undo it: 12 take away 5 is 7.",
            "- In the non-example every number is there. Nothing is unknown.",
            "",
            "DO:",
            "- Everyone, together, on three: unknown.",
            "",
            "TEACHER NOTES:",
            "Older students will meet letters for unknowns later. The box does",
            "the same job.",
        ],
    )


def vocab_strategy(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.15, 4.90, 0.55, "35 + " + BOX + " = 80",
                size=28, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        K.mini_jumps(sl, x + 0.70, y + 0.80, 3.90, ["35", "40", "80"],
                     ["+5", "+40"], size=16)
        textbox(sl, x + 0.20, y + 2.00, 4.90, 0.50, "Count on: 5 + 40 = 45", size=19,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.15, 4.90, 0.55, "35 + " + BOX + " = 80",
                size=28, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 0.95, 4.90, 0.60, "35 + 80 = 115", size=30,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 2.00, 4.90, 0.50, "Not a plan - it ignores the =.",
                size=19, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Strategy",
        "A strategy is a way to solve a problem. We choose the one that fits.",
        ["The box is a part, so count on", "from 35 to 80. The box is 45."],
        ["Adding every number you can see.", "It ignores what the = means."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A strategy is a way to solve a problem.",
            "- Here the box is a part, so I count on from 35 to 80: 45.",
            "- The non-example adds every number. That is not a strategy -",
            "  it ignores what the equals sign means.",
            "",
            "DO:",
            "- Turn and tell: which strategy would you use? Voices off on the clap.",
            "",
            "TEACHER NOTES:",
            "A strategy starts from what the box is, not from the operation sign.",
        ],
    )


# ======================================================================================
# I Do - two worded problems from the week's wobbles
# ======================================================================================

def i_do_1(prs):
    slots = {}

    def base(sl):
        textbox(sl, 0.95, 2.02, 5.70, 1.10,
                ["Some people were on a bus. 17 got off.",
                 "Now 26 are on the bus. How many were on at the start?"],
                size=18, bold=True, color=BLACK, space_after=4)

    def sentence(sl):
        eq = K.equation(sl, 0.95, 3.15, [None, "-", "17", "=", "26"], size=32,
                        box_w=1.10, h=0.82, centre_w=5.60)
        slots["box"] = eq["slots"][0]

    def bar(sl):
        AL.ppw_bar(sl, 0.95, 4.20, 5.50, 43, 26, 17, hide="whole", h=0.52,
                   size=22, a_label="still on", b_label="got off")

    def undo(sl):
        textbox(sl, 0.95, 5.70, 5.60, 0.50, "26 + 4 = 30.  30 + 13 = 43.",
                size=22, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        K.fill(sl, slots["box"], "43", size=30)

    return K.step_slide(
        prs, "I Do: The Bus Problem", "teacher", base,
        [
            {"text": "Write a number sentence. The start is the box.",
             "label": "box - 17 = 26.", "draw": sentence},
            {"text": "Is the box a part or the whole? The start is the whole.",
             "label": "the bar - the box is the whole.", "draw": bar},
            {"text": "Choose: undo take away 17 by adding 17 to 26.",
             "label": "the strategy chosen: add it back.", "draw": None},
            {"text": "26 + 17 = 43. Write 43 in the box.",
             "label": "26 + 17 = 43, in the box.", "draw": undo},
        ],
        [
            "SAY:",
            "- Read the story with me. We do not know the start. That is the box.",
            "- The box is the whole: the people still on and the people who got",
            "  off, together.",
            "- To undo taking away 17, I add 17 back. 26 add 4 is 30, add 13 is 43.",
            "- Check: 43 take away 17 is 26.",
        ],
        [
            "DO:",
            "- Say the deciding question out loud: is the box a part or the whole?",
            "",
            "TEACHER NOTES:",
            "Session 1 wobble: students subtract 26 - 17 = 9 because the story",
            "says got off. The bar shows the start is the whole.",
        ],
        prompt="Part or whole? That decides the strategy.",
        final=("Check: 43 - 17 = 26", 24),
    )


def i_do_2(prs):
    box_w = 5.40 * 0.40
    lx = 3.70 - 2.70
    rx = 3.70 + 2.70 - box_w

    def base(sl):
        textbox(sl, 0.80, 2.00, 5.90, 0.90,
                ["Mia has 9 red and 7 blue beads. Jack has 8 red.",
                 "How many blue does Jack need to have the same?"],
                size=17, bold=True, color=BLACK, space_after=3)

    def balance(sl):
        AL.balance(sl, 3.70, 2.95, 5.40, "9 + 7", "8 + " + BOX, size=28,
                   pan_text_h=0.70)

    def left(sl):
        textbox(sl, lx - 0.10, 5.05, box_w + 0.20, 0.50, "16", size=28, bold=True,
                color=BLUE, align=PP_ALIGN.CENTER)

    def right(sl):
        textbox(sl, rx - 0.10, 5.05, box_w + 0.20, 0.50, "must be 16", size=20,
                bold=True, color=BLUE, align=PP_ALIGN.CENTER)

    def answer(sl):
        K.equation(sl, 0.80, 5.70, ["9", "+", "7", "=", "8", "+", "8"], size=30,
                   color=GREEN, centre_w=5.80)

    return K.step_slide(
        prs, "I Do: The Bead Problem", "teacher", base,
        [
            {"text": "Same amount means a balance: 9 + 7 = 8 + box.",
             "label": "the balance.", "draw": balance},
            {"text": "Work out Mia's side: 9 + 7 = 16.",
             "label": "Mia's side is 16.", "draw": left},
            {"text": "Jack's side must be 16 too.",
             "label": "Jack's side must be 16.", "draw": right},
            {"text": "8 + 8 = 16, so the box is 8. Not 16.",
             "label": "the box is 8.", "draw": answer},
        ],
        [
            "SAY:",
            "- The same amount - that tells me there is a balance.",
            "- Mia's side: 9 and 7 is 16.",
            "- Jack's side must be 16. He has 8, so he needs 8 more.",
            "- The box is 8, not 16. 16 is how many each person has.",
        ],
        [
            "DO:",
            "- Use real beads or cubes on a balance if you have one.",
            "",
            "TEACHER NOTES:",
            "Session 3 wobble: writing 16 in the box (= read as the answer is).",
            "A quick check: Jack has 1 fewer red, so he needs 1 more blue: 8.",
        ],
        prompt="Same amount? Then it is a balance.",
        final=("Jack needs 8 blue beads. 16 = 16.", 20),
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "32 + 50 = " + BOX), ("B", "32 + " + BOX + " = 50"),
               ("C", "50 + " + BOX + " = 32"), ("D", BOX + " - 32 = 50")]

    def draw(sl):
        textbox(sl, 0.95, 1.60, 11.10, 0.55,
                "Sam had 32 stickers. He got some more. Now he has 50.",
                size=22, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        centres = AL.option_row(sl, options, y=2.30, size=22)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[1][0], centres[1][1], 2.85,
                                         1.20)]
                    + PV.answer_banner(sl, 0.80, 3.55, 5.50, "B - the box is a part",
                                       size=21, h=0.62)),
            capture(sl, lambda: (
                AL.ppw_bar(sl, 6.90, 3.55, 5.40, 50, 32, 18, hide="b", h=0.48,
                           size=20),
                textbox(sl, 6.90, 4.70, 5.40, 0.40, "Count on 32 to 50: 18 more.",
                        size=19, bold=True, color=GREEN))),
        ]

    return hinge(
        prs, "Which number sentence fits?", None, draw,
        "Adding the two numbers you can see",
        "Students who pick A add 32 and 50 because the story says 'more'. But 50 "
        "is the whole Sam ends with, so the box is the part he got: 18.",
        [
            "SAY:",
            "- Read the story with me. Which number sentence fits?",
            "- 15 seconds. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Scan for A. Cold call one B: How do you know? I know because ...",
            "",
            "CLICK 1 - the answer, B.",
            "CLICK 2 - the bar: 50 is the whole, the box is 18.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.05, 11.30, 0.55,
                "5 birds were on a tree. Some more came. Now there are 12.",
                size=22, bold=True, color=CHALK)
        K.cubes(sl, 1.10, 2.95, (5, 7), cell=0.46)
        AL.ppw_bar(sl, 1.10, 3.75, 5.52, 12, 5, 7, h=0.52, size=22)
        K.equation(sl, 7.40, 2.85, ["5", "+", None, "=", "12"], size=34,
                   box_w=1.00, h=0.85)
        K.jump_line(sl, 7.60, 5.05, 4.60, ["5", "10", "12"],
                    jumps=[(0, 1, "+5"), (1, 2, "+2")], label_size=20)
        textbox(sl, 0.95, 5.75, 11.60, 1.10,
                ["12 is the whole. 5 is a part. The box is the other part.",
                 "Count on from 5: 5 more to 10, 2 more to 12. 5 + 2 = 7."],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "Find the Whole First",
        "The number at the end of the story is often the whole.",
        draw,
        [
            "SAY:",
            "- 12 birds at the end. That is the whole.",
            "- 5 were there first. The box is the birds that came.",
            "- Count on from 5 to 12: 5 and 2 is 7.",
            "",
            "DO:",
            "- Act it out with 12 cubes. Then try: 6 + box = 13.",
        ],
    )


# ======================================================================================
# We Do - choose the strategy for three stories
# ======================================================================================

WE_DO_ROWS = [
    ("Ben has 45 cards. He gives some away. He has 27 left.",
     "45 - " + BOX + " = 27", "18"),
    ("36 eggs go into boxes of 6. How many boxes?",
     t("6 x " + BOX + " = 36"), "6"),
    ("Ana has 12 + 8 apples. Raj has 15 + some. They have the same.",
     "12 + 8 = 15 + " + BOX, "5"),
]


def we_do(prs):
    def draw(sl):
        steps = []
        for index, (story, sentence, answer) in enumerate(WE_DO_ROWS):
            y = 2.05 + index * 1.18
            PV.panel(sl, 0.80, y, 11.95, 1.05)
            textbox(sl, 0.95, y + 0.05, 5.80, 0.95, story, size=18, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda y=y, sentence=sentence: textbox(
                sl, 6.95, y + 0.05, 3.60, 0.95, sentence, size=24, bold=True,
                color=BLUE, anchor=MSO_ANCHOR.MIDDLE, wrap=False)))
            steps.append(capture(sl, lambda y=y, answer=answer: PV.answer_banner(
                sl, 10.70, y + 0.20, 1.90, BOX + " = " + answer, size=22,
                h=0.65)))
        steps.append(capture(sl, lambda: PV.rule_banner(
            sl, 0.80, 5.75, 11.95,
            "Part, group or balance? That tells you how to undo it.", size=21,
            h=0.66)))
        return steps

    return K.reveal_slide(
        prs, "We Do: Choose the Strategy", "turntalk", draw,
        [
            "SAY:",
            "- Three stories. For each one: write the number sentence, then solve.",
            "- ASK: Story 1. Write the number sentence on your board. 20 seconds.",
            "  Write it... Chin it... Show me.",
            "- Now solve it. Turn and tell: I chose ... because the box is ...",
            "- Same routine for stories 2 and 3.",
        ],
        ["story 1: the number sentence.",
         "story 1: the box is 18.",
         "story 2: the number sentence.",
         "story 2: the box is 6.",
         "story 3: the number sentence.",
         "story 3: the box is 5.",
         "the deciding question."],
        [
            "DO:",
            "- After story 3, cold call: Why is it not 20? Bounce: Do you agree?",
            "",
            "TEACHER NOTES:",
            "Accept other correct sentences, e.g. 27 + box = 45 for story 1, or",
            "36 / 6 = box for story 2. The strategy matters more than the form.",
        ],
        prompt="Write the number sentence first. Then choose how to undo it.",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", t("56 / 8 = " + BOX)), ("B", t("8 / 56 = " + BOX)),
               ("C", t("56 x 8 = " + BOX)), ("D", "56 - 8 = " + BOX)]

    def draw(sl):
        textbox(sl, 0.95, 1.60, 11.10, 0.55,
                t("Which one finds the box in 8 x " + BOX + " = 56?"),
                size=24, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        centres = AL.option_row(sl, options, y=2.30, size=22)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[0][0], centres[0][1], 2.85,
                                         1.20)]
                    + PV.answer_banner(sl, 0.80, 3.55, 5.50, "A - divide undoes " + TIMES,
                                       size=21, h=0.62)),
            capture(sl, lambda: (
                K.equal_bar(sl, 6.90, 3.55, 5.40, 56, 8, part=7, h=0.46,
                            size=19),
                textbox(sl, 6.90, 4.70, 5.40, 0.40, t("8 x 7 = 56, so 56 / 8 = 7."),
                        size=19, bold=True, color=GREEN))),
        ]

    return hinge(
        prs, "How do we undo it?", None, draw,
        "Doing the same operation again",
        t("Students who pick C see times and times again. To undo an operation we "
          "use its inverse: divide undoes times. 56 x 8 is 448, nowhere near the box."),
        [
            "SAY:",
            "- 8 times something is 56. Which one finds the box?",
            "- 15 seconds. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Scan for B and C. Cold call one A: How do you know?",
            "",
            "CLICK 1 - the answer, A.",
            "CLICK 2 - the bar: 56 in 8 equal parts of 7.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        K.equation(sl, 0.95, 2.05, ["2", TIMES, None, "=", "14"], size=36,
                   box_w=1.10, h=0.90, centre_w=5.60)
        K.groups(sl, 1.30, 3.20, 2, 7, ring_w=2.10, ring_h=1.30, gap=0.50)
        textbox(sl, 7.20, 2.25, 5.20, 1.90,
                ["2 equal groups make 14.", "Half of 14 is 7.",
                 t("14 / 2 = 7")],
                size=26, bold=True, color=GREEN, space_after=8)
        textbox(sl, 0.95, 5.00, 11.60, 1.30,
                ["Times makes the groups. To undo it, share the total back out.",
                 "Halve 14: 7 in each group. So the box is 7.",
                 "Check: double 7 is 14."],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "Halve It to Undo a Double",
        "Undo times by sharing back out. Halving undoes doubling.",
        draw,
        [
            "SAY:",
            "- 2 times something is 14. That is a double.",
            "- To undo a double, I halve. Half of 14 is 7.",
            "",
            "DO:",
            "- Share 14 counters onto 2 plates. Then try 2 x box = 18.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_p1(sl, x, y, w, h):
    AL.ppw_bar(sl, x + 0.05, y + 0.12, 1.75, 8, 5, 3, hide="b", h=0.34, size=14)
    textbox(sl, x + 1.95, y + 0.00, w - 1.95, 0.94,
            ["8 birds. Some fly.", "5 stay.", "8 - " + BOX + " = 5", BOX + " = 3"],
            size=12, bold=True, color=GREEN, space_after=0, wrap=False)


def _worked_p2(sl, x, y, w, h):
    textbox(sl, x, y - 0.02, w, 0.94,
            ["45 cards. Gave some. 27 left.", "45 - " + BOX + " = 27",
             "27 + 18 = 45, so " + BOX + " = 18"],
            size=13, bold=True, color=GREEN, space_after=3)


def _worked_p3(sl, x, y, w, h):
    textbox(sl, x, y - 0.02, w, 0.94,
            ["12 + 8 = 15 + " + BOX, "Left side: 20", "15 + 5 = 20, so " + BOX
             + " = 5"], size=13, bold=True, color=GREEN, space_after=3)


PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, find the whole.", "Next, write the sentence.",
               "Then, undo it."],
     "worked": _worked_p1, "ex_h": 1.36,
     "questions": [("9 fish. Some go. 4 stay.", "5 went  (9 - " + BOX + " = 4)"),
                   ("7 cats + some dogs = 15", "8 dogs  (7 + " + BOX + " = 15)"),
                   ("2 bags, same in each: 16", "8 in each  (2 " + TIMES + " " + BOX
                    + " = 16)")]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, find the total.", "Next, write a sentence.",
               "Then, undo to solve it."],
     "worked": _worked_p2, "ex_h": 1.36, "a_size": 15,
     "q_size": 15,
     "questions": [("$64 game. Ana has $38. Need?", "$26 more  (38 + " + BOX + " = 64)"),
                   ("56 chairs, rows of 7. Rows?", t("8 rows  (7 x " + BOX + " = 56)")),
                   ("Shared by 4: 9 each. Total?", t("36 in all  (" + BOX + " / 4 = 9)"))]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, find the side you know.", "Next, make both sides match.",
               "Then, look for more answers."],
     "worked": _worked_p3, "ex_h": 1.36, "a_size": 15,
     "questions": [("14 + 9 = 13 + " + BOX, "10  (1 less, then 1 more)"),
                   ("Different: " + BOX + " + △ = 9 + 6", "e.g. 10 + 5 and 7 + 8"),
                   ("28 - 9 = 29 - " + BOX, "10  (both 1 more)")]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Choose the Strategy", PARTS,
        [
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every question is a story or a balance. Write the number sentence",
            "  first, then choose how to undo it.",
            "- Part 3 (h): the box and the triangle are different numbers.",
            "  There is more than one answer. Find two.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Cubes and counters out.",
            "- Enabling Scaffold for anyone who needs the bars drawn.",
            "",
            "CLICK 1 to 9 - the answers to (a) to (i), one at a time.",
            "",
            "TEACHER NOTES:",
            "(d) Ana needs $26: count on 38 to 40 to 60 to 64 (2 + 20 + 4).",
            "(h) box and triangle are two different numbers that make 15:",
            "10 + 5, 8 + 7, 11 + 4 ... (9 + 6 is already there, so ask for new ones).",
            "",
            "WATCH FOR:",
            "- (g) answered as 23 (14 + 9). That is the answer-after-equals habit.",
        ],
        top_line="Work in your grid book. Write the number sentence, then solve it.",
    )


def _worked_ext(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.62,
            "Tom buys 3 packs of 6 pens. He gives away 5. How many are left?",
            size=15, bold=True, color=BLACK)
    K.chain(sl, x + 0.05, y + 1.05, [3, 18, 13], [TIMES + " 6", "- 5"],
            box_w=0.95, arrow_w=1.10, h=0.66, size=24)
    textbox(sl, x, y + 1.85, w, 0.90,
            [t("Step 1: 3 x 6 = 18 pens."), "Step 2: 18 - 5 = 13 pens left."],
            size=16, bold=True, color=GREEN, space_after=4)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, find what you need to know first.",
         "Next, write a number sentence for each step.",
         "Then, check the answer fits the story."],
        _worked_ext,
        [
            ("The class needs 48 muffins. Muffins come in boxes of 6. They have 2 "
             "boxes. How many more boxes?", t("6 more  (48 / 6 = 8, then 8 - 2 = 6)")),
            (t("4 x 9 = 6 x " + BOX + ". Find the box. Explain."),
             "6, because both sides are 36."),
            (t("Write a story for " + BOX + " / 5 = 7. Then solve it."),
             "35. e.g. 35 cards shared by 5 friends: 7 each."),
        ],
        [
            "SAY:",
            "- The Extension is for when Parts 1 to 3 are done.",
            "- These need two steps. Decide which step comes first.",
            "",
            "DO:",
            "- Extension sheet for students who finish these.",
            "",
            "CLICK 1 to 3 - the answers to (j) to (l), one at a time.",
            "",
            "TEACHER NOTES:",
            "Level 5: (j) chains division and subtraction; (k) is an equivalent",
            "sentence with x (VC2M5A02); (l) asks students to build the story",
            "from the equation. Accept any story that is equal sharing or grouping.",
            "",
            "WATCH FOR:",
            "- (j) answered as 8: they stopped after step 1.",
        ],
        blurb="Level 5: two steps",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Algebra: Review and Apply - Choose the Strategy",
    header_notes=[
        "SAY:",
        "- This week we learnt three tools for finding a missing number.",
        "- Today we choose the right tool for each problem.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 4 of 4 - review and application, no new concept.",
        "Decision points today: Hinge 1 (part or whole in a story) and Hinge 2",
        "(undo with the inverse).",
    ],
    review_focus="Time: Reading Time to the Minute",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Time. Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the time unit. Keep it brisk.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Our Three Tools",
    launch_materials="Cubes, counters, and a balance scale if you have one",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your partner.",
        "",
        "DO:",
        "- Have cubes and counters on tables for anyone who wants to model.",
    ],
    launch=launch,
    intention="We are learning to choose a strategy to find a missing number in a "
              "problem.",
    criteria=["I can find a missing number with a fact to 20.",
              "I can write a number sentence for a story.",
              "I can choose to undo or balance, and say why."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is the Level 2 floor. Criterion 3 asks students to justify",
        "their choice of strategy - listen for part, group or balance.",
    ],
    word_a="Unknown",
    word_b="Strategy",
    mini_a=mini_unknown,
    mini_b=mini_strategy,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_unknown,
    vocab_b=vocab_strategy,
    explore_title="Review and Apply: Choose the Strategy",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Your Turn slides work straight into the grid book. Print the",
        "  Practice sheet only if your class needs paper today.",
        "- Print the Enabling Scaffold for students who need the bars drawn.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Complete on your whiteboard. Hold it up before you go.",
    exit_questions=("A book costs $45. Zoe has $28. How much more does she need?",
                    t("7 x " + BOX + " = 63 and 50 = 41 + " + BOX
                      + ". Find both boxes.")),
    exit_blanks=["Answer: ____", "Strategy: ____"],
    exit_size=19,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard. Two questions.",
        "- When you finish: Write it... Chin it... Show me.",
        "- Write the answer and the strategy you chose.",
        "",
        "DO:",
        "- 3 minutes, silent. Circulate and scan boards.",
        "",
        "TEACHER NOTES:",
        "Answers: $17 (28 + box = 45). 9 (63 / 7) and 9 (41 + 9 = 50).",
        "",
        "WATCH FOR:",
        "- $73 on question 1 - added the numbers. Note who for next week.",
    ],
    reflect_criteria=["I can find a missing number with a fact to 20.",
                      "I can write a number sentence for a story.",
                      "I can choose a strategy and say why."],
    reflect_question="Turn and talk: which tool do you trust most, and why?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner which tool you trust most, and why.",
        "",
        "TEACHER NOTES:",
        "Looking for: part, group or balance named as the reason for the choice.",
    ],
)

# The Reflect slide repeats the success criteria word for word.
SESSION_4["reflect_criteria"] = SESSION_4["criteria"]
