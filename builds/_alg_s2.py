"""
Session 2 - The Equals Sign Means the Same As (Year 3/4, Term 4 Week 3).

Core: VC2M4A01 - find unknown values in addition and subtraction equations
using the properties of numbers and operations: balances (6 + 8 = box + 10) and
relational thinking (27 - 14 = 17 - 4 is true because both numbers moved 10).
VC2M3A02 - mental strategies with larger numbers.

Floor: VC2M2A02 - facts to 20 on both pans. Ceiling: VC2M5A02 - the same
balance with multiplication and division (3 x 5 = 30 / box).

The session turns on one misreading: "=" as "the answer comes next". Hinge 1
checks it directly; hinge 2 checks the relational move for subtraction.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, capture, gap_bar, gap_pair, textbox,
)
import _alg_vis as AL
import _frac_vis as V
from _alg_vis import big, step_at
from _alg_common import (
    do_now, organiser,
    built, hinge, reteach, review_slide, vocab_card, you_do_extension,
    you_do_parts,
)

BOX = AL.BOX
X = "×"
DIV = "÷"


# ======================================================================================
# Daily Review - place value: expanded (factor) form
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Expanded (Factor) Form",
        "Write each number in factor form, or turn the factor form back into "
        "a number.",
        [
            {"q": "362", "a": "3 %s 100 + 6 %s 10 + 2 %s 1" % (X, X, X)},
            {"q": "4815",
             "a": "4 %s 1000 + 8 %s 100 + 1 %s 10 + 5 %s 1" % (X, X, X, X)},
            {"q": "7 %s 1000 + 2 %s 100 + 9 %s 1 = ?" % (X, X, X), "a": "7209"},
            {"q": "5060", "a": "5 %s 1000 + 6 %s 10" % (X, X)},
        ],
        [
            "SAY:",
            "- Daily Review. Place value again.",
            "- Factor form shows each digit times its place: 3 times 100, plus 6",
            "  times 10, plus 2 times 1.",
            "- Number 3 goes the other way. Number 4 has two zeros - think about",
            "  what you write for them.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "A zero digit can be left out of factor form, or written as 0 x 100.",
            "Both are correct; say so on number 4.",
            "",
            "WATCH FOR:",
            "- Number 3 written as 729. The tens place is empty and needs a zero.",
        ],
        question_size=24,
        answer_size=20,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Session 1",
        [
            {"q": "35 + %s = 50" % BOX, "a": "%s = 15" % BOX},
            {"q": "%s - 12 = 20" % BOX, "a": "%s = 32" % BOX},
        ],
        [
            "SAY:",
            "- Do Now. Two missing numbers from earlier this week.",
            "- Ask yourself the four questions. Boards up on three.",
            "",
            "TEACHER NOTES:",
            "Answers: 15 (50 - 35) and 32 (20 + 12).",
            "Ask: was the box a part or the whole?",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
        ],
    )


# ======================================================================================
# Number Fluency - multiples of 3 and 4, counting back and beyond 40
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 3 and 4"

FLUENCY_MODEL = dict(
    title="I Do: Counting Back in Threes",
    icon_name="teacher",
    prompt="Watch the ones digits. What do you notice?",
    items=[36, 33, 30, 27, 24, 21, 18, 15, 12, 9],
    step_text="-3",
    steps=[
        {"show": [0, 1, 2], "text": "Start at 36. Take 3 each time: 36, 33, 30."},
        {"show": [3], "flag": 3, "flag_text": "1 ten = 10 ones",
         "text": "30 - 3: no ones to take. Rename 1 ten as 10 ones. "
                 "10 - 3 = 7, so 27."},
        {"show": [4, 5, 6, 7, 8, 9],
         "text": "Keep taking 3: 24, 21, 18, 15, 12, 9."},
    ],
    rule="Counting back in 3s lands on the same multiples of 3.",
    note_lines=[
        "SAY:",
        "- Yesterday we counted up in threes. Today we count back.",
        "- 36, 33, 30. Now 30 take away 3. There are no ones to take.",
        "- So we rename. 1 ten becomes 10 ones. 10 take 3 is 7. 27.",
        "- Keep going back to 9.",
        "",
        "DO:",
        "- Choral count each box as it appears.",
        "",
        "CLICK 1 - the first three numbers.",
        "CLICK 2 - 27, and the rename.",
        "CLICK 3 - the rest of the sequence.",
        "BEFORE CLICK 4 - boards: what do you notice about the ones "
        "digits?",
        "CLICK 4 - the big idea.",
        "",
        "TEACHER NOTES:",
        "Renaming backwards is the move students find harder. Say 1 ten becomes",
        "10 ones every time the count crosses a ten.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Fours Beyond 40",
    icon_name="whiteboard",
    items=[32, 36, None, 44, None, 52, 56, None, 64, 68],
    step_text="+4",
    prompt="Write the three missing numbers on your whiteboard.",
    steps=[
        {"fill": [(2, "40")], "flag": 2,
         "text": "36 + 4 is 10 ones. Rename them as 1 ten: 40."},
        {"fill": [(4, "48")], "text": "44 + 4 = 48."},
        {"fill": [(7, "60")], "flag": 7,
         "text": "56 + 4 = 60. The ones went past 9, so rename again."},
    ],
    rule="Multiples of 4: the ones digits repeat 2, 6, 0, 4, 8.",
    note_lines=[
        "SAY:",
        "- Your turn. Count in fours past 40 and fill the red boxes.",
        "- Boards up when you have all three.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 40, 48 and 60.",
        "",
        "CLICK 1 - 40, and the rename.",
        "CLICK 2 - 48.",
        "CLICK 3 - 60, and the rename.",
        "CLICK 4 - the pattern.",
        "",
        "WATCH FOR:",
        "- Boards showing 50 instead of 60. That student added a ten but did",
        "  not count the ones: 6 and 4 ones is 10 ones, 1 more ten.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 3 and 4",
    worked=dict(
        items=[24, 28, 32, None, None],
        step_text="+4",
        answers={3: "36", 4: "40"},
        caption="24, 28, 32, 36, 40",
        hints=[
            "First, find the jump: 28 - 24 = 4.",
            "Next, add the jump to the last number.",
            "Then, check the jump is the same every time.",
        ],
    ),
    questions=[
        ("12, 15, 18, __, __", "21, 24"),
        ("20, 24, 28, __, __", "32, 36"),
        ("30, 27, 24, __, __", "21, 18"),
        ("40, 36, __, __, 24", "32, 28"),
        ("39, __, 45, __, 51", "42, 48"),
        ("Is 51 a multiple of 3?", "Yes: 48, 51, 54"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Numbers 3 and 4 count back. Check which way the jump goes.",
        "",
        "DO:",
        "- 6 to 8 minutes. Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 5 has gaps on both sides of 45. Students find the jump from",
        "39 to 45 first: 6 in two jumps, so 3 each.",
    ],
)


# ======================================================================================
# Launch - is it balanced?
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.balance_shapes(AL.balance(
                sl, 3.40, 2.30, 5.00, "7 + 8", "15", size=30))),
            capture(sl, lambda: V.answer_banner(
                sl, 1.00, 4.70, 4.80, "Both sides are 15.", size=22, h=0.62)),
            capture(sl, lambda: AL.balance_shapes(AL.balance(
                sl, 9.80, 2.30, 5.00, "7 + 8", "6 + 9", size=30))
                + V.answer_banner(sl, 7.40, 4.70, 4.80, "Both sides are 15.",
                                  size=22, h=0.62)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.00, 5.85, 11.20,
                "The equals sign means \"is the same as\".", size=24, h=0.70)),
        ]

    return built(
        prs, "Is It Balanced?", "materials", draw,
        [
            "SAY:",
            "- A balance is level when both sides weigh the same.",
            "- 7 and 8 on this side. 15 on that side. Is it level? Yes.",
            "- Now 7 and 8 on one side, and 6 and 9 on the other. Is it level?",
            "- Both sides are 15. So 7 + 8 = 6 + 9 is true.",
            "- The equals sign does not mean the answer comes next. It means both",
            "  sides are the same.",
            "",
            "DO:",
            "- Use a real balance scale and cubes if you have one.",
            "- Ask before click 3: what could go on the other side to keep it",
            "  level?",
            "",
            "CLICK 1 - the first balance.",
            "CLICK 2 - both sides are 15.",
            "CLICK 3 - the second balance.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Some students read = as do the sum now. This launch sets up the",
            "whole session; come back to the balance whenever that shows up.",
        ],
        prompt="Look at both sides. Are they the same amount?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_equals(sl, cx, top, cw, ch):
    AL.balance(sl, cx, top + 0.30, 3.60, "7 + 8", "15", size=22, pan_text_h=0.62)


def mini_equation(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.10, top + 0.90, 4.20, 0.80, "6 + 8 = %s + 10" % BOX,
            size=34, bold=True, color=CHALK, align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Equals sign. It means is the same as.",
    "- Equation. Two amounts joined by an equals sign.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "",
    "TEACHER NOTES:",
    "Say is the same as every time you read an equals sign this lesson.",
]


def vocab_equals(prs):
    def example(sl, x, y, w, h):
        AL.balance(sl, x + w / 2.0, y + 0.30, 4.40, "7 + 8", "6 + 9", size=26)

    def nonexample(sl, x, y, w, h):
        AL.balance(sl, x + w / 2.0, y + 0.30, 4.40, "3 + 4", "7 + 2", size=26,
                   right_color=RED)

    return vocab_card(
        prs, "Equals sign",
        "The equals sign means \"is the same as\". Both sides have the same "
        "value.",
        ["7 + 8 = 6 + 9", "Both sides are 15."],
        ["3 + 4 = 7 + 2 is not true.", "7 is not the same as 9."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- The equals sign means is the same as.",
            "- 7 plus 8 is the same as 6 plus 9. Both are 15.",
            "- Non-example: 3 plus 4 is 7. 7 plus 2 is 9. Not the same, so we",
            "  cannot put an equals sign between them.",
            "",
            "DO:",
            "- Ask: what could replace the 2 to make it true? (0)",
            "",
            "TEACHER NOTES:",
            "Read the sign aloud as is the same as all lesson, never makes.",
        ],
    )


def vocab_equation(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x, y + 0.70, w, 0.90, "6 + 8 = %s + 10" % BOX, size=40,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x, y + 0.70, w, 0.90, "6 + 8", size=40, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return vocab_card(
        prs, "Equation",
        "An equation says two amounts are equal. It always has an equals sign.",
        ["Two amounts with = between them.", "The box makes both sides equal."],
        ["6 + 8 is one amount.", "There is no equals sign, so no equation."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An equation says two amounts are equal. It has an equals sign.",
            "- 6 plus 8 is the same as a box plus 10.",
            "- The non-example is just one amount. Nothing is equal to it yet.",
            "",
            "DO:",
            "- Ask students to turn 6 + 8 into an equation on their whiteboard.",
            "",
            "TEACHER NOTES:",
            "Accept 6 + 8 = 14 and also 6 + 8 = 7 + 7. The second one is the",
            "thinking this session wants.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.balance_shapes(AL.balance(
                sl, 3.55, 2.30, 5.30, "6 + 8", "%s + 10" % BOX, size=30)))
            + step_at(sl, 6.90, 2.30, 1, "Find the side you can work out: "
                                         "6 + 8 = 14."),
            capture(sl, lambda: [
                textbox(sl, 0.90, 4.55, 2.20, 0.46, "is 14", size=24, bold=True,
                        color=GREEN, align=PP_ALIGN.CENTER),
                textbox(sl, 4.00, 4.55, 2.20, 0.46, "must be 14", size=24,
                        bold=True, color=RED, align=PP_ALIGN.CENTER)])
            + step_at(sl, 6.90, 3.15, 2, "The other side must also be 14."),
            capture(sl, lambda: big(sl, 0.90, 5.15, 5.40,
                                    "%s + 10 = 14,  %s = 4" % (BOX, BOX),
                                    size=30, color=GREEN))
            + step_at(sl, 6.90, 4.00, 3, "What adds to 10 to make 14? 4."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.90, 6.05, 5.40, "6 + 8 = 4 + 10", size=28, h=0.66))
            + step_at(sl, 6.90, 4.85, 4, "Check: both sides are 14."),
        ]

    return built(
        prs, "Make Both Sides the Same", "teacher", draw,
        [
            "SAY:",
            "- 6 plus 8 is the same as a box plus 10.",
            "- I start with the side I can work out. 6 and 8 is 14.",
            "- The equals sign tells me the other side must be 14 too.",
            "- What goes with 10 to make 14? 4. So the box is 4.",
            "- Check: 6 and 8 is 14. 4 and 10 is 14. Same.",
            "",
            "DO:",
            "- Point at each pan as you say its value.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Where is the box? On the right. What do I know? The left side, 6 + 8.",
            "- What makes it balance? The right side must be 14 too. 4 and 10 is 14.",
            "- Check it: 14 and 14. Same.",
            "",
            "CLICK 1 - the balance.",
            "CLICK 2 - what each side is worth.",
            "CLICK 3 - finding the box.",
            "CLICK 4 - the check.",
            "",
            "TEACHER NOTES:",
            "Students who write 14 in the box are reading = as the answer comes",
            "next. That is hinge 1 - expect it.",
        ],
        prompt="6 + 8 = %s + 10. What makes both sides the same?" % BOX,
    )


def i_do_2(prs):
    def draw(sl):
        top, arrows, bottom = [], [], []

        def pair():
            got = gap_pair(sl, 1.10, 2.35, "14", "27", "4", "17", "10 less",
                           bar_w=2.90, box_w=1.00, shift=-0.0,
                           top_label="gap 13", bottom_label="gap 13")
            top.extend(got[0])
            arrows.extend(got[1])
            bottom.extend(got[2])
        capture(sl, pair)
        return [
            top + step_at(sl, 6.90, 2.30, 1,
                          "Compare the first numbers: 27 to 17 is 10 less."),
            arrows + bottom + step_at(sl, 6.90, 3.15, 2,
                                      "Compare the second numbers: 14 to 4 is "
                                      "10 less."),
            step_at(sl, 6.90, 4.00, 3,
                    "Both moved the same way, so the gap stays 13."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.90, 6.05, 5.40, "True: 27 - 14 = 17 - 4", size=26,
                h=0.66))
            + step_at(sl, 6.90, 4.85, 4, "So it is true. No sums needed."),
        ]

    return built(
        prs, "True or False Without Working It Out", "teacher", draw,
        [
            "SAY:",
            "- Is 27 take away 14 the same as 17 take away 4?",
            "- I will not work out both sides. I compare the numbers instead.",
            "- 27 to 17 is 10 less. 14 to 4 is 10 less.",
            "- When both numbers in a take-away move the same way, the gap stays",
            "  the same. So it is true.",
            "",
            "DO:",
            "- Slide two rulers or strips along together to show the gap stays.",
            "",
            "CLICK 1 - the first gap: 14 to 27.",
            "CLICK 2 - both numbers 10 less: 4 to 17.",
            "CLICK 3 - the gap stays the same.",
            "CLICK 4 - true.",
            "",
            "TEACHER NOTES:",
            "For take-away, both numbers move the same way. For adding, one goes",
            "up and one goes down. Hinge 2 checks students keep these apart.",
        ],
        prompt="Is 27 - 14 = 17 - 4 true or false?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "13"), ("B", "7"), ("C", "19"), ("D", "3")]

    def draw(sl):
        centres = AL.option_row(sl, options, y=2.20, h=1.00, size=34)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[1][0], centres[1][1], 2.90,
                                         1.20)]
                    + V.answer_banner(sl, 0.80, 3.42, 5.55, "B - 7", size=26,
                                      h=0.64)
                    + [textbox(sl, 0.80, 4.20, 5.55, 0.46,
                               "8 + 5 = 13 and 7 + 6 = 13", size=20, bold=True,
                               color=CHALK, align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: AL.balance_shapes(AL.balance(
                sl, 9.50, 3.36, 4.60, "8 + 5", "7 + 6", size=24,
                pan_text_h=0.60))),
        ]

    return hinge(
        prs, "8 + 5 = %s + 6. What is the box?" % BOX,
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "The answer comes after =",
        "Students who choose A work out 8 + 5 = 13 and write 13 in the box. "
        "They read = as \"the answer is\". But = means both sides are the "
        "same: 13 + 6 is 19, not 13. The box is 7, because 7 + 6 = 13.",
        [
            "SAY:",
            "- 8 plus 5 is the same as a box plus 6. What is the box?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the balance, level.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, "
            "sideways or down.",
            "COLD CALL: ask a non-volunteer who chose the right letter: "
            "How do you know? Then the class: Do you agree? Add one "
            "thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        AL.balance(sl, 3.60, 2.35, 5.20, "4 + 3", "%s + 5" % BOX, size=30)
        textbox(sl, 6.80, 2.30, 5.60, 2.00,
                ["Left side: 4 + 3 = 7.", "The right side must be 7 too.",
                 "%s + 5 = 7, so the box is 2." % BOX],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 5.20, 11.40,
                        "4 + 3 = 2 + 5. Both sides are 7.", size=24, h=0.66)

    return reteach(
        prs, "Balance It With Cubes",
        "4 + 3 = %s + 5. Make both sides the same." % BOX,
        draw,
        [
            "SAY:",
            "- 4 and 3 is 7. Put 7 cubes on this side.",
            "- The other side already has 5. How many more to make it level?",
            "- 2 more. So the box is 2.",
            "",
            "DO:",
            "- Use a balance scale or two cube towers stood side by side.",
            "- Try next: 5 + 4 = box + 6. The box is 3.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.balance_shapes(AL.balance(
                sl, 3.55, 2.30, 5.30, "15 + 9", "14 + %s" % BOX, size=30)))
            + step_at(sl, 6.90, 2.30, 1, "Compare: 14 is 1 less than 15."),
            capture(sl, lambda: [
                textbox(sl, 0.90, 4.55, 2.20, 0.46, "15 -> 14", size=22,
                        bold=True, color=RED, align=PP_ALIGN.CENTER),
                textbox(sl, 4.00, 4.55, 2.20, 0.46, "1 less", size=22,
                        bold=True, color=RED, align=PP_ALIGN.CENTER)])
            + step_at(sl, 6.90, 3.15, 2, "So the box must be 1 more than 9."),
            capture(sl, lambda: big(sl, 0.90, 5.15, 5.40, "%s = 10" % BOX,
                                    size=32, color=GREEN))
            + step_at(sl, 6.90, 4.00, 3, "9 and 1 more is 10."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.90, 6.05, 5.40, "15 + 9 = 24 and 14 + 10 = 24", size=22,
                h=0.66))
            + step_at(sl, 6.90, 4.85, 4, "Check: both sides are 24."),
        ]

    return built(
        prs, "We Do: Keep It Balanced", "turntalk", draw,
        [
            "SAY:",
            "- 15 plus 9 is the same as 14 plus a box.",
            "- Turn and talk: how did 15 change into 14?",
            "- 1 less. To keep the balance, the other number must be 1 more.",
            "- Turn and talk: what is 1 more than 9? Boards up.",
            "- Check by working out both sides: 24 and 24.",
            "",
            "DO:",
            "- Turn and talk before each click. Boards up for the box.",
            "",
            "CLICK 1 - the balance.",
            "CLICK 2 - 1 less on one side.",
            "CLICK 3 - so 1 more on the other.",
            "CLICK 4 - the check.",
            "",
            "TEACHER NOTES:",
            "Students may just work out 15 + 9 = 24 and then 24 - 14 = 10. That",
            "is fine; praise it, then show the faster compare move.",
        ],
        prompt="15 + 9 = 14 + %s. Can you find the box without adding 15 + 9?" % BOX,
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "30 - 12 = 28 - 10"), ("B", "30 - 12 = 32 - 10"),
               ("C", "30 + 12 = 28 + 10"), ("D", "30 - 12 = 18 + 10")]

    def draw(sl):
        centres = AL.option_grid(sl, options, y=2.15, h=0.74, size=26)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[0][0], centres[0][1], 6.00,
                                         0.98)]
                    + V.answer_banner(sl, 0.80, 4.02, 4.60, "A is true", size=26,
                                      h=0.64)),
            capture(sl, lambda: [
                gap_bar(sl, 5.70, 3.98, 3.00, "12", "30", box_w=0.80,
                        box_h=0.50, size=18),
                gap_bar(sl, 5.70, 4.62, 3.00, "10", "28", box_w=0.80,
                        box_h=0.50, size=18),
                textbox(sl, 10.40, 3.98, 2.20, 0.50, "gap 18", size=19,
                        bold=True, color=GREEN, anchor=MSO_ANCHOR.MIDDLE),
                textbox(sl, 10.40, 4.62, 2.20, 0.50, "gap 18", size=19,
                        bold=True, color=GREEN, anchor=MSO_ANCHOR.MIDDLE)]),
        ]

    return hinge(
        prs, "Which one is TRUE?",
        "Do not work them all out. Compare the numbers, then show me a letter.",
        draw,
        "Balancing take-away like adding",
        "Students who choose B moved one number up and one down. That keeps "
        "an addition the same, but not a take-away. For take-away both "
        "numbers must move the same way, so the gap stays 18. 32 - 10 is 22.",
        [
            "SAY:",
            "- Four equations. Only one is true.",
            "- Compare the numbers on each side instead of working them out.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the two gaps, both 18.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, "
            "sideways or down.",
            "COLD CALL: ask a non-volunteer who chose the right letter: "
            "How do you know? Then the class: Do you agree? Add one "
            "thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        gap_bar(sl, 1.20, 2.45, 3.60, "5", "12", box_w=0.95, box_h=0.70, size=24)
        gap_bar(sl, 0.80, 3.55, 3.60, "4", "11", box_w=0.95, box_h=0.70, size=24)
        textbox(sl, 6.90, 2.45, 1.80, 0.70, "gap 7", size=24, bold=True,
                color=GREEN, anchor=MSO_ANCHOR.MIDDLE)
        textbox(sl, 6.50, 3.55, 1.80, 0.70, "gap 7", size=24, bold=True,
                color=GREEN, anchor=MSO_ANCHOR.MIDDLE)
        textbox(sl, 0.95, 4.60, 11.40, 1.60,
                ["12 to 11 is 1 less. 5 to 4 is 1 less.",
                 "Both numbers slid the same way, so the gap did not change.",
                 "12 - 5 = 11 - 4 is true. Both are 7."],
                size=21, color=BLACK, space_after=8)

    return reteach(
        prs, "Same Gap, Same Answer",
        "For take-away, slide both numbers the same way.",
        draw,
        [
            "SAY:",
            "- 12 take away 5 is the gap between 5 and 12. It is 7.",
            "- Slide both numbers 1 less: 11 and 4. The gap is still 7.",
            "- So 12 - 5 = 11 - 4 is true.",
            "",
            "DO:",
            "- Hold two fingers 7 cubes apart on a number track, then slide both.",
            "- Try next: is 15 - 6 = 14 - 5 true? Yes, both are 9.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_mild(sl, x, y, w, h):
    AL.equal_bars(sl, x + 0.20, y, w - 1.00, [(7, 8, "7", "8"), (6, 9, "6", "9")],
                  h=0.34, gap=0.06, total="15")
    textbox(sl, x, y + 0.80, w, 0.32, "7 + 8 = 6 + 9   True", size=16,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


def _ex_core(sl, x, y, w, h):
    AL.equal_bars(sl, x + 0.20, y, w - 1.00,
                  [(6, 8, "6", "8"), (4, 10, BOX, "10")],
                  h=0.34, gap=0.06, total="14")
    textbox(sl, x, y + 0.80, w, 0.32, "6 + 8 = %s + 10:  %s = 4" % (BOX, BOX),
            size=16, bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


def _ex_relational(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.36, "27 - 14 = 17 - 4", size=19, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER, wrap=False)
    textbox(sl, x, y + 0.38, w, 0.34, "27 to 17: 10 less.  14 to 4: ____",
            size=14, bold=True, color=RED, align=PP_ALIGN.CENTER, wrap=False)
    textbox(sl, x, y + 0.80, w, 0.32, "Finish it: It is ____ because ____.",
            size=15, bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


YOU_DO_PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, work out the left side.", "Next, work out the right side.",
               "Then, write true or false."],
     "worked": _ex_mild,
     "questions": [("5 + 6 = 4 + 7", "True. 11 and 11"),
                   ("9 + 3 = 10 + 3", "False. 12 and 13"),
                   ("8 + 8 = 10 + 6", "True. 16 and 16")]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, work out the full side.", "Next, make the other side match.",
               "Then, check both sides."],
     "worked": _ex_core,
     "questions": [("9 + 7 = %s + 10" % BOX, "%s = 6" % BOX),
                   ("25 + 18 = 20 + %s" % BOX, "%s = 23" % BOX),
                   ("50 - 15 = %s - 20" % BOX, "%s = 55" % BOX)]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, compare the numbers.", "Next, did they move the right way?",
               "Then: It is ___ because ___."],
     "worked": _ex_relational,
     "questions": [("46 + 29 = 45 + 30", "True. 1 less, then 1 more"),
                   ("63 - 18 = 65 - 20", "True. Both 2 more"),
                   ("38 + 24 = 40 + 26", "False. Both 2 more: 62, 66")]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Balance the Equation", YOU_DO_PARTS,
        top_line="Work in your grid book. Start with Part 1. Choose your model: balance, bars or cubes.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Part 1: work out both sides. Same means true.",
            "- Part 2: make the other side match. Part 3: compare the numbers",
            "  instead of working them out, then check if you like.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides.",
            "- Print the Enabling Scaffold for anyone who needs the bars drawn.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same",
            "order. Reveal each answer when most of the room has it.",
            "Part 1: (a) true  (b) false  (c) true.",
            "Part 2: (d) 6  (e) 23  (f) 55.",
            "Part 3: (g) true  (h) true  (i) false.",
            "The Part 3 example is half-finished on purpose: finish it together",
            "(14 to 4 is 10 less; it is true because the gap stays 13).",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (f) answered as 15. Those students subtracted 35 - 20; the box is",
            "  the start, so 35 + 20.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.50, "3 %s 5 = 30 %s %s" % (X, DIV, BOX), size=26,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    AL.equal_bars(sl, x + 0.40, y + 0.66, 3.80, [(1, 1, "15", "15")], h=0.42,
                  size=18, total="30")
    AL.fact_lines(sl, x + 0.10, y + 1.24, w - 0.20,
                  ["Left side: 3 %s 5 = 15." % X,
                   "30 %s %s = 15, and 30 is 2 groups of 15." % (DIV, BOX)],
                  size=16, color=BLACK, gap=0.38)
    textbox(sl, x, y + 2.08, w, 0.44, "%s = 2" % BOX, size=24, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, work out the side you can.", "Next, make the other side match.",
         "Then, check with the inverse."],
        _ex_extension,
        [
            ("4 %s 6 = 48 %s %s" % (X, DIV, BOX),
             "%s = 2, because 48 %s 2 = 24" % (BOX, DIV)),
            ("True or false?  15 %s 3 = 30 %s 6" % (DIV, DIV),
             "True. Both sides are 5."),
            ("Mia has 3 bags of 8 marbles. Leo has the same number of marbles "
             "in 4 bags. How many in each of Leo's bags?",
             "3 %s 8 = 24.  24 %s 4 = 6 marbles." % (X, DIV)),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- The same balance idea, now with times and divide.",
            "- Work out the side you can, then make the other side match.",
            "",
            "DO:",
            "- Print the Extension sheet for anyone who wants more room.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 2. (k) true, both are 5. (l) 6 marbles.",
            "This is the Level 5 descriptor VC2M5A02.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who say false because 30 and 6 are bigger. Both",
            "  numbers doubled, so the answer stays the same.",
        ],
        blurb="Level 5: times and divide",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Algebra: The Equals Sign Means the Same As",
    header_notes=[
        "SAY:",
        "- Yesterday we undid adding and subtracting to find a missing number.",
        "- Today the missing number can be on either side of the equals sign.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 2 of 4. Have a balance scale and cubes on the",
        "front bench if the school has one.",
        "",
        "PRIOR KNOWLEDGE: Session 1 (part-part-whole bars, the inverse) and facts to",
        "20. If Session 1's exit ticket was weak, run its re-teach slides first.",
    ],
    review_focus="Expanded (Factor) Form",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value again.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Week 2 place value unit. Keep it brisk.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Is It Balanced?",
    launch_materials="Balance scale and connecting cubes",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes. I need the balance.",
        "",
        "DO:",
        "- Set up a balance scale with cubes if the school has one. The slide",
        "  works on its own if not.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 2)),
    intention="We are learning that the equals sign means \"is the same as\" and "
              "using it to find missing numbers.",
    criteria=["I can say if both sides are the same.",
              "I can find a missing number to balance an equation.",
              "I can say true or false without working it out."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion uses facts to 20. The second is today's new move.",
        "The third is the reasoning - comparing instead of calculating.",
    ],
    word_a="Equals sign",
    word_b="Equation",
    mini_a=mini_equals,
    mini_b=mini_equation,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_equals,
    vocab_b=vocab_equation,
    explore_title="The Equals Sign Means the Same As",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Practice sheet has the same questions as the first Your Turn",
        "  slide, with room to work. Print it only if your class needs paper.",
        "  Click the link to open it.",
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
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Lee says 12 + 9 = 21 + 10. Is Lee right? Find the "
                    "mistake and fix it.",
                    "True or false? 54 - 19 = 55 - 20. Explain how you know."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 2 needs a reason, not just true or false.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: Lee is not right - 21 + 10 is 31, not 21. It should be",
        "12 + 9 = 11 + 10. True - both numbers are 1 more, so the gap stays 35.",
        "",
        "WATCH FOR:",
        "- Students who say Lee is right still read = as the answer comes next.",
        "  Revisit the balance with them before Session 3.",
    ],
    reflect_criteria=["I can say if both sides are the same.",
                      "I can find a missing number to balance an equation.",
                      "I can say if an equation is true without working it out."],
    reflect_question="Turn and talk: what does the equals sign mean?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner what the equals sign means.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: is the same as. Tomorrow: the same undo idea with",
        "multiplication and division.",
    ],
)
