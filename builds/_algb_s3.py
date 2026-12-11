"""
Session 3 - The Equals Sign Means the Same As (Year 3/4, Term 4 Week 3).

Core: VC2M4A01 - find unknown values in numerical equations involving addition
and subtraction, using the properties of numbers and operations: balances
(7 + 8 = 6 + box, 6 + 8 = box + 10) and relational thinking (27 - 14 = 17 - 4
is true because both numbers are 10 less). VC2M3A02 for the mental strategies.

Floor: VC2M2A02 - partitions of 10 and facts to 20 (6 + 4 = 7 + 3, both 10).
Every Mild item and both re-teach slides sit there.

Ceiling: VC2M5A02 - equivalent number sentences with multiplication and
division (3 x 5 = 30 / box, 15 / 3 = 30 / 6). Extension only.

This is the hardest move of the week, which is why it comes after both inverse
sessions: the box is no longer "the answer after the equals".

Daily Review (as briefed): angles - quarter, half and three-quarter turns
compared to a right angle. Fluency (as briefed): multiples of 6 and 7.
"""

from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
import _pv_vis as PV
import _ang_vis as ANG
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
# Daily Review - turns compared to a right angle
# ======================================================================================

def _dial(fraction):
    def draw(sl, x, y, w, h):
        ANG.turn_dial(sl, x + w / 2.0, y + h * 0.44, min(h * 0.40, 1.05),
                      fraction, start_label=False)
    return draw


def _angle(base, size):
    def draw(sl, x, y, w, h):
        r, cx, cy = ANG.fit_figure(x + 0.30, y + 0.10, w - 0.60, h - 0.30,
                                   base, size)
        ANG.angle_figure(sl, cx, cy, r, base, size)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Turns and Right Angles",
        "Grey is where the pointer started. Red is where it finished. Name the "
        "turn. How many right angles?",
        [
            {"q": "Name the turn.", "a": "Quarter turn = 1 right angle",
             "draw": _dial(0.25)},
            {"q": "Name the turn.", "a": "Half turn = 2 right angles",
             "draw": _dial(0.5)},
            {"q": "Name the turn.", "a": "Three-quarter turn = 3 right angles",
             "draw": _dial(0.75)},
            {"q": "More or less than a right angle?",
             "a": "More - bigger than a quarter turn", "draw": _angle(0, 125)},
        ],
        [
            "SAY:",
            "- Daily Review. Turns and right angles.",
            "- A quarter turn is the same as one right angle.",
            "- For each dial, name the turn and say how many right angles.",
            "",
            "DO:",
            "- About 20 seconds each. Write it... Chin it... Show me.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval from the Week 1 angles unit. A half turn is greater",
            "than a right angle and is the same as 2 right angles.",
            "",
            "WATCH FOR:",
            "- Number 4 called a right angle because it looks big. Hold a",
            "  right-angle tester (a folded paper corner) against it.",
        ],
        question_size=17,
        answer_size=16,
        columns=4,
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 6 and 7
# ======================================================================================

FLUENCY_FOCUS = "Multiples of 6 and 7"

FLUENCY_MODEL = dict(
    title="I Do: Counting in Multiples of 6",
    icon_name="teacher",
    prompt="Start at 6. Add 6 every time. Watch the ones digit.",
    items=[6, 12, 18, 24, 30, 36, 42, 48, 54, 60],
    step_text="+6",
    steps=[
        {"show": [2, 3], "flag": [1, 3],
         "text": "6 + 6 is 12 ones: rename, 12. Then 18, and 8 + 6 renames: 24."},
        {"show": [4, 5], "flag": 4,
         "text": "24 + 6: 4 + 6 is 10 ones - rename as 1 ten. 30, then 36."},
        {"show": [6, 7], "flag": 6,
         "text": "36 + 6 is 12 ones. Rename again: 42. Then 48."},
        {"show": [8, 9], "flag": [8, 9],
         "text": "48 + 6 is 14 ones: rename, 54. 54 + 6 is 10 ones: rename, 60."},
    ],
    rule="Pattern rule: add 6. Every 6s fact is double the 3s fact.",
    note_lines=[
        "SAY:",
        "- Multiples of 6. Start at 6 and add 6 each time.",
        "- 18 add 6. 8 ones and 6 ones is 14 ones.",
        "- 10 of those ones become 1 ten. So we write 24.",
        "- Count with me to 60. Listen for the renames.",
        "",
        "DO:",
        "- Choral count the sequence back once it is all on screen.",
        "",
        "CLICK 1 - 18 and 24, with the renames into 12 and 24 flagged.",
        "CLICK 2 - 30 and 36, with the rename flagged.",
        "CLICK 3 - 42 and 48, with the rename flagged.",
        "CLICK 4 - 54 and 60, with both renames flagged.",
        "CLICK 5 - the pattern rule.",
        "",
        "TEACHER NOTES:",
        "Double the 3s: 3 x 4 = 12, so 6 x 4 = 24. Multiples of 6 are always even.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 7",
    icon_name="whiteboard",
    prompt="Write the missing multiples of 7 on your whiteboard.",
    items=[7, 14, None, 28, None, 42, None, 56, None, 70],
    step_text="+7",
    steps=[
        {"fill": [(2, "21")], "flag": [1, 2],
         "text": "7 + 7 is 14 ones: rename. 14 + 7 is 11 ones: rename again, 21."},
        {"fill": [(4, "35")], "flag": [4, 5],
         "text": "28 + 7 is 15 ones: rename, 35. 35 + 7 is 12 ones: rename, 42."},
        {"fill": [(6, "49")], "flag": 7,
         "text": "42 + 7 = 49, no rename. 49 + 7 is 16 ones: rename, 56."},
        {"fill": [(8, "63")], "flag": [8, 9],
         "text": "56 + 7 is 13 ones: rename, 63. 63 + 7 is 10 ones: rename, 70."},
    ],
    rule="Pattern rule: add 7. A 7s fact is a 5s fact and a 2s fact added.",
    note_lines=[
        "SAY:",
        "- Your turn. Multiples of 7. Write the four missing numbers.",
        "- Most jumps need a rename. Show each one.",
        "- Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 2 minutes. Scan the boards before each click.",
        "",
        "CLICK 1 - 21, with the renames into 14 and 21 flagged.",
        "CLICK 2 - 35, with the renames into 35 and 42 flagged.",
        "CLICK 3 - 49, and the rename into 56 flagged.",
        "CLICK 4 - 63, with the renames into 63 and 70 flagged.",
        "CLICK 5 - the pattern rule.",
        "",
        "TEACHER NOTES:",
        "7 x 6 = 5 x 6 + 2 x 6 = 30 + 12 = 42. That is the Level 4 split-array",
        "strategy, and it is how most students will reach the 7s.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 6 and 7",
    worked=dict(
        items=[66, 72, None, 84, None, 96],
        step_text="+6",
        answers={2: "78", 4: "90"},
        caption="Rule: add 6",
        hints=[
            "First, find the jump between two numbers.",
            "Next, add the same jump each time.",
            "Then, rename when the ones go past 9.",
            "Going down? The rule is take away.",
        ],
    ),
    questions=[
        ("6, 12, 18, __, __", "24, 30"),
        ("7, 14, 21, __, __", "28, 35"),
        ("30, 36, __, 48, __", "42, 54"),
        ("35, __, 49, __, 63", "42, 56"),
        ("60, 54, 48, __, __", "42, 36"),
        ("70, 63, __, __, 42", "56, 49"),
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
        "Number 6 counts back in 7s: 63 take away 7 crosses a ten, so 1 ten",
        "becomes 10 ones - renaming in reverse.",
    ],
)


# ======================================================================================
# Launch - two ways to make 10 (Level 2 partitions)
# ======================================================================================

def launch(prs):
    def draw(sl):
        def row(y, counts, text):
            K.cubes(sl, 1.10, y, counts, cell=0.46)
            textbox(sl, 6.05, y - 0.08, 3.00, 0.62, text, size=30, bold=True,
                    color=BLACK)

        return [
            capture(sl, lambda: row(2.35, (6, 4), "6 + 4 = 10")),
            capture(sl, lambda: row(3.30, (7, 3), "7 + 3 = 10")),
            capture(sl, lambda: K.equation(sl, 1.10, 4.30,
                                           ["6", "+", "4", "=", "7", "+", "3"],
                                           size=38, color=BLUE)),
            capture(sl, lambda: PV.rule_banner(
                sl, 1.10, 5.55, 11.20,
                "= means is the same as. Both sides are 10.", size=23, h=0.72)),
        ]

    return K.reveal_slide(
        prs, "Two Ways to Make 10", "materials", draw,
        [
            "SAY:",
            "- Here are 10 cubes: 6 orange and 4 blue. 6 + 4 = 10.",
            "- Here are 10 more: 7 orange and 3 blue. 7 + 3 = 10.",
            "- Both trains are 10. So I can write 6 + 4 = 7 + 3.",
            "- The equals sign does not mean the answer comes next.",
            "- It means is the same as.",
        ],
        ["6 + 4 = 10.",
         "7 + 3 = 10.",
         "6 + 4 = 7 + 3.",
         "the big idea: = means is the same as."],
        [
            "DO:",
            "- Hold the two real cube trains side by side: same length.",
            "",
            "TEACHER NOTES:",
            "Level 2 floor: partitions of 10 (10 birds in 2 trees). Some of you",
            "may remember making 10; if this feels new, that is okay.",
        ],
        prompt="Are these two trains the same?",
    )


# ======================================================================================
# Vocabulary - equals sign, equivalent
# ======================================================================================

def mini_equals(sl, cx, top, cw, ch):
    AL.balance(sl, cx, top + 0.25, 3.80, "6 + 4", "7 + 3", size=22,
               pan_text_h=0.62)


def mini_equivalent(sl, cx, top, cw, ch):
    K.pair_bars(sl, cx - 1.65, top + 0.45, 0.22, [(7, 8), (6, 9)], h=0.46,
                size=18)
    textbox(sl, cx - 2.00, top + 1.70, 4.00, 0.50, "same length, same value",
            size=18, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Equals sign. It means is the same as.",
    "- Equivalent. Worth the same amount.",
    "",
    "DO:",
    "- Everyone, together, on three: is the same as.",
    "",
    "TEACHER NOTES:",
    "Many students read = as 'the answer is'. Today replaces that with",
    "'is the same as' - say it every time you point at one.",
]


def vocab_equals(prs):
    def example(sl, x, y, w, h):
        AL.balance(sl, x + w / 2.0, y + 0.10, 4.40, "7 + 8", "6 + 9", size=26,
                   pan_text_h=0.70)
        textbox(sl, x + 0.20, y + 2.15, 4.90, 0.50, "15 is the same as 15.",
                size=19, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.20, y + 0.40, 4.90, 0.70, "4 + 5 = 9 + 2", size=34,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.40, 4.90, 0.80,
                ["Left side is 9. Right side is 11.", "Not the same - not equal."],
                size=19, bold=True, color=RED, align=PP_ALIGN.CENTER,
                space_after=4)

    return vocab_card(
        prs, "Equals sign",
        "The equals sign means 'is the same as'. Both sides have the same value.",
        ["7 + 8 = 6 + 9", "Both sides are 15, so it balances."],
        ["4 + 5 = 9 + 2 is wrong.", "The answer 9 was written next, but 9 + 2 is 11."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- The equals sign means is the same as.",
            "- 7 + 8 is 15. 6 + 9 is 15. Same, so the balance is level.",
            "- Now the non-example. Someone wrote the answer, 9, then kept going.",
            "- 9 + 2 is 11. 9 is not the same as 11. That is not equal.",
            "",
            "DO:",
            "- Turn and tell: what does = mean? Voices off on the clap.",
            "",
            "TEACHER NOTES:",
            "The non-example is the running-on habit (4 + 5 = 9 + 2 = 11). It is",
            "the most common way the equals sign is misused.",
        ],
    )


def vocab_equivalent(prs):
    def example(sl, x, y, w, h):
        K.pair_bars(sl, x + 0.50, y + 0.30, 0.27, [(7, 8), (6, 9)], h=0.55,
                    size=22, label_w=0.0)
        textbox(sl, x + 0.20, y + 1.80, 4.90, 0.50, "Same length. Both 15.",
                size=19, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        K.pair_bars(sl, x + 0.50, y + 0.30, 0.27, [(7, 8), (6, 7)], h=0.55,
                    size=22)
        textbox(sl, x + 0.20, y + 1.80, 4.90, 0.50, "15 and 13 - not the same.",
                size=19, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Equivalent",
        "Equivalent means having the same value. 7 + 8 and 6 + 9 are equivalent.",
        ["7 + 8 and 6 + 9 are both 15.", "They are equivalent."],
        ["7 + 8 and 6 + 7 are 15 and 13.", "They are not equivalent."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Equivalent means worth the same.",
            "- Look at the bars. 7 and 8 make the same length as 6 and 9.",
            "- In the non-example the bars are different lengths: 15 and 13.",
            "",
            "DO:",
            "- Everyone, together, on three: equivalent.",
            "",
            "TEACHER NOTES:",
            "Equal-length bars are the picture students should carry: two",
            "equivalent expressions are the same length.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

BAL_CX, BAL_Y, BAL_W = 3.70, 2.25, 5.40


def i_do_1(prs):
    box_w = BAL_W * 0.40
    lx = BAL_CX - BAL_W / 2.0
    rx = BAL_CX + BAL_W / 2.0 - box_w

    def base(sl):
        AL.balance(sl, BAL_CX, BAL_Y, BAL_W, "7 + 8", "6 + " + BOX, size=30)

    def same(sl):
        textbox(sl, 0.80, 4.48, 5.80, 0.44, "left side  =  right side", size=20,
                bold=True, color=ORANGE, align=PP_ALIGN.CENTER)

    def left(sl):
        textbox(sl, lx - 0.10, 4.95, box_w + 0.20, 0.50, "15", size=28, bold=True,
                color=BLUE, align=PP_ALIGN.CENTER)

    def right(sl):
        textbox(sl, rx - 0.10, 4.95, box_w + 0.20, 0.50, "must be 15", size=20,
                bold=True, color=BLUE, align=PP_ALIGN.CENTER)

    def answer(sl):
        K.equation(sl, 0.80, 5.65, ["7", "+", "8", "=", "6", "+", "9"], size=32,
                   color=GREEN, centre_w=5.80)

    return K.step_slide(
        prs, "I Do: Make It Balance", "teacher", base,
        [
            {"text": "= means both sides are the same amount.",
             "label": "left side = right side.", "draw": same},
            {"text": "Work out the side we know: 7 + 8 = 15.",
             "label": "the left side is 15.", "draw": left},
            {"text": "So the right side must be 15 too.",
             "label": "the right side must be 15.", "draw": right},
            {"text": "6 + 9 = 15, so the box is 9.",
             "label": "the box is 9.", "draw": answer},
        ],
        [
            "SAY:",
            "- 7 + 8 equals 6 + something. The equals sign means is the same as.",
            "- So the two sides must be the same amount, like a level balance.",
            "- I work out the side I know. 7 + 8 is 15.",
            "- The right side must be 15 as well. 6 and what make 15? 9.",
            "- The box is 9. Not 15 - 15 is the total of each side.",
        ],
        [
            "DO:",
            "- If you have a balance scale, put 7 and 8 cubes on one pan and 6 on",
            "  the other. Add cubes until it levels.",
            "",
            "TEACHER NOTES:",
            "This is the elaboration's example (7 + 8 = 6 + 9). Say 'is the same",
            "as' every time you point at the equals sign.",
        ],
        prompt="7 + 8 = 6 + " + BOX + ". What makes both sides the same?",
        final=("Both sides are 15. It balances.", 22),
    )


def i_do_2(prs):
    def base(sl):
        textbox(sl, 0.80, 2.05, 5.80, 0.70, "27 - 14  =  17 - 4", size=34,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def first(sl):
        textbox(sl, 0.80, 2.85, 5.80, 0.44, "27 to 17: 10 less", size=20,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    def second(sl):
        textbox(sl, 0.80, 3.30, 5.80, 0.44, "14 to 4: also 10 less", size=20,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    def line_a(sl):
        textbox(sl, 0.60, 4.40, 1.20, 0.40, "Left", size=17, bold=True,
                color=CHALK)
        K.mini_jumps(sl, 1.80, 3.80, 4.40, ["14", "27"], ["+13"], size=17)

    def line_b(sl):
        textbox(sl, 0.60, 5.65, 1.20, 0.40, "Right", size=17, bold=True,
                color=CHALK)
        K.mini_jumps(sl, 1.80, 5.05, 4.40, ["4", "17"], ["+13"], size=17)

    return K.step_slide(
        prs, "I Do: True Without Working It Out", "teacher", base,
        [
            {"text": "Compare across the =. 27 and 17: 17 is 10 less.",
             "label": "27 and 17 - 10 less.", "draw": first},
            {"text": "14 and 4: 4 is also 10 less.",
             "label": "14 and 4 - also 10 less.", "draw": second},
            {"text": "Both numbers moved the same, so the gap stays the same.",
             "label": "the left gap, 14 to 27.", "draw": line_a},
            {"text": "Check on the number lines: both gaps are 13.",
             "label": "the right gap, 4 to 17.", "draw": line_b},
        ],
        [
            "SAY:",
            "- Is this true? I am not going to work out both sides first.",
            "- I look across the equals sign. 27 and 17. 17 is 10 less.",
            "- 14 and 4. 4 is 10 less too.",
            "- Both numbers moved down 10, so the gap between them stays the same.",
            "- The number lines check it: both gaps are 13. It is true.",
        ],
        [
            "DO:",
            "- Trace each jump with your finger as it appears.",
            "",
            "TEACHER NOTES:",
            "This is the elaboration's example: the common difference is 13.",
            "Relational thinking - compare the numbers, not the answers.",
        ],
        prompt="Is it true? Look across the equals sign first.",
        final=("True. Both sides are 13.", 24),
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "12"), ("B", "8"), ("C", "16"), ("D", "3")]

    def draw(sl):
        textbox(sl, 0.95, 1.62, 11.20, 0.70, "7 + 5 = " + BOX + " + 4", size=34,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        centres = AL.option_row(sl, options, y=2.62, h=0.90, size=30)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[1][0], centres[1][1], 2.85,
                                         1.10)]
                    + PV.answer_banner(sl, 0.80, 3.80, 5.50, "B - 8", size=24,
                                       h=0.62)
                    + [textbox(sl, 0.80, 4.55, 5.50, 0.46, "7 + 5 = 8 + 4",
                               size=24, bold=True, color=GREEN,
                               align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: (
                K.pair_bars(sl, 7.10, 3.85, 0.40, [(7, 5), (8, 4)], h=0.55,
                            size=22),
                textbox(sl, 7.10, 5.15, 4.80, 0.40, "Same length: both 12.",
                        size=19, bold=True, color=CHALK))),
        ]

    return hinge(
        prs, "What goes in the box?", None, draw,
        "The answer goes after the equals",
        "Students who pick A work out 7 + 5 = 12 and write 12, reading = as 'the "
        "answer is'. But = means the same as: 12 + 4 is 16, not 12.",
        [
            "SAY:",
            "- 7 + 5 equals something + 4. What goes in the box?",
            "- 15 seconds. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Count the As before you click. Cold call one B: How do you know?",
            "",
            "CLICK 1 - the answer, B.",
            "CLICK 2 - the bars: 7 and 5 the same length as 8 and 4.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        K.cubes(sl, 1.10, 2.30, (6, 4), cell=0.46)
        K.cubes(sl, 1.10, 3.00, (7, 3), cell=0.46)
        textbox(sl, 6.00, 2.20, 3.00, 0.62, "6 + 4 = 10", size=28, bold=True)
        textbox(sl, 6.00, 2.90, 3.00, 0.62, "7 + 3 = 10", size=28, bold=True)
        AL.balance(sl, 10.60, 2.15, 3.80, "6 + 4", "7 + 3", size=22,
                   pan_text_h=0.62)
        textbox(sl, 0.95, 4.60, 11.60, 1.70,
                ["Both trains are 10 cubes long.",
                 "So 6 + 4 = 7 + 3. The equals sign means is the same as.",
                 "To find a box, make the two sides the same length:",
                 "5 + 5 = 6 + " + BOX + ". 5 + 5 is 10, and 6 + 4 is 10. The box is 4."],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "Same Length, Same Amount",
        "Equal means the same amount on both sides.",
        draw,
        [
            "SAY:",
            "- Two trains of 10. 6 and 4, then 7 and 3.",
            "- Same length, so 6 + 4 is the same as 7 + 3.",
            "- Now 5 + 5 = 6 + something. 5 + 5 is 10. 6 and what make 10? 4.",
            "",
            "DO:",
            "- Build both trains with real cubes and hold them side by side.",
            "- Then try 8 + 2 = 9 + box together on whiteboards.",
        ],
    )


# ======================================================================================
# We Do - true or false without working it all out
# ======================================================================================

WE_DO_ROWS = [
    ("8 + 7 = 9 + 6", True, "9 is 1 more, 6 is 1 less."),
    ("6 + 8 = 4 + 10", True, "4 is 2 less, 10 is 2 more."),
    ("25 + 10 = 35 + 5", False, "35 is 10 more, but 5 is not 10 less."),
    ("20 - 6 = 21 - 7", True, "Both 1 more, so the gap stays 14."),
]


def we_do(prs):
    def draw(sl):
        steps = []
        for index, (sentence, ok, reason) in enumerate(WE_DO_ROWS):
            y = 2.10 + index * 0.88
            PV.panel(sl, 0.80, y, 11.95, 0.76)
            textbox(sl, 0.95, y, 4.20, 0.76, sentence, size=28, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda y=y, ok=ok, reason=reason:
                                 K.verdict(sl, 5.35, y + 0.07, 7.30, ok, reason,
                                           size=19)))
        steps.append(capture(sl, lambda: PV.rule_banner(
            sl, 0.80, 5.80, 11.95,
            "Adding: if one number goes up, the other comes down. Taking away: both move together.",
            size=18, h=0.66)))
        return steps

    return K.reveal_slide(
        prs, "We Do: True or False?", "turntalk", draw,
        [
            "SAY:",
            "- True or false? Do not work out both sides. Look across the equals.",
            "- ASK: Number 1. Thumbs up for true, down for false. 10 seconds.",
            "  Voices off. Show me.",
            "- Turn and tell your partner why. I know it is ... because ...",
            "- Same routine for each row.",
        ],
        ["row 1: TRUE.",
         "row 2: TRUE.",
         "row 3: FALSE.",
         "row 4: TRUE.",
         "the rule for spotting a balance."],
        [
            "DO:",
            "- After row 3, cold call one student: How do you know it is false?",
            "  Bounce: Do you agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "Row 3: 25 + 10 = 35, but 35 + 5 = 40. Row 4: both numbers went up 1,",
            "so 20 - 6 and 21 - 7 are both 14 (subtraction keeps the gap).",
        ],
        prompt="Thumbs up for true, thumbs down for false. Then say why.",
        extra_icons=("thumb",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "9 + 6 = 10 + 4"), ("B", "9 + 6 = 10 + 5"),
               ("C", "9 + 6 = 15 + 3"), ("D", "9 + 6 = 8 + 9")]

    def draw(sl):
        centres = AL.option_row(sl, options, y=2.25, size=21)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[1][0], centres[1][1], 2.85,
                                         1.20)]
                    + PV.answer_banner(sl, 0.80, 3.48, 5.50, "B - both sides 15",
                                       size=22, h=0.62)),
            capture(sl, lambda: (
                K.pair_bars(sl, 6.90, 3.48, 0.30, [(9, 6), (10, 5)], h=0.52,
                            size=20),
                textbox(sl, 6.90, 4.70, 5.40, 0.40,
                        "Same length. 10 is 1 more, 5 is 1 less.", size=18,
                        bold=True, color=CHALK))),
        ]

    return hinge(
        prs, "Which equation is TRUE?",
        "Look across the equals sign. Show A, B, C or D.", draw,
        "Anything starting with the answer",
        "Students who pick C see 15, the answer to 9 + 6, and stop reading. "
        "15 + 3 is 18, so the sides are not the same. Both sides must match.",
        [
            "SAY:",
            "- Which equation is true? Look across the equals sign.",
            "- 15 seconds. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Scan for C. Cold call one B: How do you know? Stretch: make A true.",
            "",
            "CLICK 1 - the answer, B.",
            "CLICK 2 - the bars: 9 and 6 the same length as 10 and 5.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        K.equation(sl, 0.95, 2.05, ["8", "+", "4", "=", "6", "+", None], size=34,
                   box_w=1.00, h=0.85)
        K.cubes(sl, 1.10, 3.20, (8, 4), cell=0.44)
        K.cubes(sl, 1.10, 3.80, (6, 6), cell=0.44)
        textbox(sl, 6.60, 3.12, 6.00, 0.55, "8 + 4 = 12", size=26, bold=True)
        textbox(sl, 6.60, 3.72, 6.00, 0.55, "6 + 6 = 12", size=26, bold=True,
                color=GREEN)
        textbox(sl, 0.95, 4.75, 11.60, 1.60,
                ["Work out the side you know: 8 + 4 = 12.",
                 "The other train must be 12 cubes long too.",
                 "6 and 6 make 12, so the box is 6. Both trains are the same length."],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "Make the Trains Match",
        "Work out one side. Make the other side the same.",
        draw,
        [
            "SAY:",
            "- 8 + 4 is 12 cubes. The other side must be 12 too.",
            "- 6 and how many more make 12? 6. The box is 6.",
            "",
            "DO:",
            "- Build both trains. Then try 9 + 3 = 10 + box.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_p1(sl, x, y, w, h):
    K.pair_bars(sl, x + 0.10, y + 0.06, 0.16, [(5, 5), (6, 4)], h=0.32, size=13,
                gap=0.10)
    textbox(sl, x + 1.90, y + 0.04, w - 1.90, 0.80,
            ["5 + 5 = 6 + " + BOX, "10 = 6 + 4"], size=13, bold=True,
            color=GREEN, space_after=6, wrap=False)


def _worked_p2(sl, x, y, w, h):
    textbox(sl, x, y - 0.02, w, 0.94,
            ["7 + 8 = 6 + " + BOX, "Left side: 7 + 8 = 15", "6 + 9 = 15, so " + BOX
             + " = 9"], size=13, bold=True, color=GREEN, space_after=3)


def _worked_p3(sl, x, y, w, h):
    textbox(sl, x, y - 0.02, w, 0.94,
            ["8 + 7 = 9 + 6", "8 up 1 to 9. 7 down 1 to 6.", "So it is TRUE."],
            size=13, bold=True, color=GREEN, space_after=3)


PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, add the side you know.", "Next, the other side matches.",
               "Then, find the box."],
     "worked": _worked_p1, "ex_h": 1.36,
     "questions": [("4 + 6 = 5 + " + BOX, "5"),
                   ("9 + 1 = 8 + " + BOX, "2"),
                   ("7 + 7 = 10 + " + BOX, "4")]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, work out the full side.", "Next, the other side matches.",
               "Then, find the box."],
     "worked": _worked_p2, "ex_h": 1.36,
     "questions": [("6 + 8 = " + BOX + " + 10", "4"),
                   ("13 + 9 = 12 + " + BOX, "10"),
                   ("25 + 18 = 30 + " + BOX, "13")]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, compare across the =.", "Next, see how each one moved.",
               "Then, say true or false."],
     "worked": _worked_p3, "ex_h": 1.36, "a_size": 14,
     "questions": [("16 + 9 = 15 + 10", "True: 1 less, then 1 more"),
                   ("34 - 15 = 24 - 5", "True: both 10 less"),
                   ("45 - 20 = 46 - 20", "False: 25 and 26")]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Make It Balance", PARTS,
        [
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every part has a worked example. Copy how it is set out.",
            "- Parts 1 and 2: work out the side you know, then make them match.",
            "- Part 3: do not work it all out. Look across the equals sign.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Cubes on the tables.",
            "- Enabling Scaffold for anyone who needs the balances drawn.",
            "",
            "CLICK 1 to 9 - the answers to (a) to (i), one at a time.",
            "",
            "TEACHER NOTES:",
            "Part 2 (f): 25 + 18 = 43, and 30 + 13 = 43. A strong student sees",
            "25 up 5 to 30, so 18 must come down 5 to 13.",
            "",
            "WATCH FOR:",
            "- (d) answered as 14. That is the answer-after-equals habit again:",
            "  14 + 10 is 24, not 14.",
        ],
        top_line="Work in your grid book. Start with Part 1, then Parts 2 and 3.",
    )


def _worked_ext(sl, x, y, w, h):
    AL.balance(sl, x + w / 2.0, y + 0.05, 4.60, t("3 x 5"), t("30 / " + BOX),
               size=24, pan_text_h=0.66)
    textbox(sl, x, y + 1.95, w, 0.86,
            [t("Left side: 3 x 5 = 15."),
             t("30 / " + BOX + " must be 15. 30 / 2 = 15, so " + BOX + " = 2.")],
            size=15, bold=True, color=GREEN, space_after=4)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, work out the side you know.", "Next, the other side must match.",
         "Then, undo to find the box."],
        _worked_ext,
        [
            ("Mia has 4 boxes of 6 eggs. Leo has the same number of eggs, in "
             "boxes of 12. How many boxes has Leo?",
             t("2, because 4 x 6 = 24 and 12 x 2 = 24")),
            (t("Is 15 / 3 = 30 / 6 true? Explain without working out both "
               "sides."),
             "True. 30 is double 15, and 6 is double 3."),
            (t("3 x 4 = " + BOX + " x 2. Hint: 4 is 2 x 2."),
             t("6, because 3 x 2 x 2 = 6 x 2 = 12")),
        ],
        [
            "SAY:",
            "- The Extension is for when Parts 1 to 3 are done.",
            "- New move: the balance works for times and divide too.",
            "",
            "DO:",
            "- Extension sheet for students who finish these.",
            "",
            "CLICK 1 to 3 - the answers to (j) to (l), one at a time.",
            "",
            "TEACHER NOTES:",
            "Level 5 (VC2M5A02): equivalent number sentences with x and /. (k)",
            "is relational: both numbers doubled, so the answer stays 5. (l) uses",
            "the associative property: 3 x (2 x 2) = (3 x 2) x 2.",
            "",
            "WATCH FOR:",
            "- (j) answered as 24. That is the eggs, not Leo's boxes: write it as",
            "  4 x 6 = 12 x box, then balance it.",
        ],
        blurb="Level 5: balance with " + TIMES + " and " + DIV,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Algebra: The Equals Sign Means the Same As",
    header_notes=[
        "SAY:",
        "- We have learnt to undo. Today: what the equals sign really means.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 3 of 4 - the hardest idea of the week.",
        "A balance scale if you have one, and cubes. Decision points today:",
        "Hinge 1 (= is not 'the answer is') and Hinge 2 (true across the =).",
    ],
    review_focus="Angles: Turns and Right Angles",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Angles. Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Week 1 angles unit. Keep it brisk.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Making 10",
    launch_materials="Connecting cubes, and a balance scale if you have one",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes. I need the cubes.",
        "",
        "DO:",
        "- Make two trains of 10 before the lesson: 6 and 4, then 7 and 3.",
    ],
    launch=launch,
    intention="We are learning that the equals sign means 'is the same as', and "
              "to make both sides balance.",
    criteria=["I can make 10 two ways, like 6 + 4 = 7 + 3.",
              "I can find the box that makes both sides the same.",
              "I can say if an equation is true without working it all out."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is the Level 2 partitions of 10 and is reachable for",
        "everyone. Criterion 3 is relational thinking - the hardest move.",
    ],
    word_a="Equals sign",
    word_b="Equivalent",
    mini_a=mini_equals,
    mini_b=mini_equivalent,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_equals,
    vocab_b=vocab_equivalent,
    explore_title="The Equals Sign Means the Same As",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Your Turn slides work straight into the grid book. Print the",
        "  Practice sheet only if your class needs paper today.",
        "- Print the Enabling Scaffold for students who need the balances drawn.",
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
    exit_questions=("8 + 9 = 10 + " + BOX + ". What is the box?",
                    "True or false: 34 + 19 = 35 + 18? How do you know?"),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard. Two questions.",
        "- When you finish: Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 3 minutes, silent. Circulate and scan boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 7 (both sides 17). True - 35 is 1 more and 18 is 1 less.",
        "",
        "WATCH FOR:",
        "- 17 on question 1. Revisit Hinge 1's misconception in tomorrow's",
        "  review lesson.",
    ],
    reflect_criteria=["I can make 10 two ways.",
                      "I can find the box that balances.",
                      "I can say if an equation is true."],
    reflect_question="Turn and talk: what does the equals sign mean?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner what the equals sign means.",
        "",
        "TEACHER NOTES:",
        "Looking for: is the same as. Tomorrow: putting the whole week together.",
    ],
)

# The Reflect slide repeats the success criteria word for word.
SESSION_3["reflect_criteria"] = SESSION_3["criteria"]
