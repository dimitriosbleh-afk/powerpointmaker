"""
Session 2 - Subtract in Columns and Rename (Year 3/4, Term 4 Week 4).

Core: VC2M3N04 - subtract three-digit numbers using place value to partition and
regroup; VC2M4N06 - efficient written strategies; VC2M4A01 - the inverse
relationship, used to check a subtraction by adding.

Floor: VC2M2N04 - subtract two-digit numbers (52 - 27 with blocks). Ceiling:
VC2M5N08 / N09 - estimating to check reasonableness, in money problems.

The rename runs the other way to Session 1: when the top digit is too small, 1
of the next unit up becomes 10 of this unit. Hinge 1 checks "smaller from
bigger"; Hinge 2 checks renaming without reducing the column it came from.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, add_shape, capture, textbox,
)
import _frac_vis as V
import _va_vis as VA
from _va_vis import HEADS, alg_slide, mini_set_out, option_row, ring
from _va_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)


# ======================================================================================
# Daily Review - algebra: follow and create a multiplying pattern rule
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Multiplying Pattern Rules",
        "Follow the rule, or find it. Write your answer on your whiteboard.",
        [
            {"q": "Start at 2. Multiply by 2 each time. Write the next 3 numbers.",
             "a": "4, 8, 16"},
            {"q": "Rule: multiply by 3.   1, 3, 9, __", "a": "27"},
            {"q": "What is the rule?   5, 10, 20, 40, __", "a": "Multiply by 2. Next: 80"},
            {"q": "Make your own: start at 3, multiply by __. Write 4 numbers.",
             "a": "Many answers, like × 2: 3, 6, 12, 24"},
        ],
        [
            "SAY:",
            "- Daily Review. Algebra from last week: pattern rules that multiply.",
            "- Some give you the rule. Number 3 makes you find it.",
            "- Write it... chin it... show me.",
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
            "Spaced retrieval of VC2M4N10: follow and create algorithms that use",
            "multiplication to make a set of numbers. Recall, not new teaching.",
            "",
            "WATCH FOR:",
            "- Number 3: boards showing 50 (adding 10). Ask: is it plus 10 every",
            "  time? 10 to 20 is plus 10, but 20 to 40 is plus 20. It doubles.",
        ],
        question_size=21,
        answer_size=22,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Add in Columns",
        [
            {"q": "256 + 167", "a": "423"},
            {"q": "Fix it: 385 + 247 = 522", "a": "No renames were done. It is 632."},
        ],
        [
            "SAY:",
            "- Do Now. Yesterday's column adding.",
            "- Number 2 has a mistake. Find it, then fix it.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- 2 minutes. Scan boards before each click.",
            "",
            "CLICK 1 - 423.",
            "CLICK 2 - the fix.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Session 1 (VTLM 2.0 Revisit and review). Number 2",
            "is a worked example with an error: 12 ones and 12 tens were written as",
            "2 and 2 with nothing renamed.",
        ],
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 8, back and beyond 80
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 8"

FLUENCY_MODEL = dict(
    title="I Do: Counting Back in Eights",
    icon_name="teacher",
    prompt="Count back from 80. Watch the ones digits.",
    items=[80, 72, 64, 56, 48, 40, 32, 24, 16, 8],
    step_text="-8",
    steps=[
        {"show": [0, 1], "flag": 1, "flag_text": "1 ten = 10 ones",
         "text": "80 - 8: no ones to take from. Rename 1 ten as 10 ones: 72."},
        {"show": [2, 3, 4], "text": "Keep taking 8: 64, 56, 48."},
        {"show": [5, 6, 7, 8, 9], "text": "40, 32, 24, 16, 8. Back to the first one."},
    ],
    rule="Counting back by 8, the ones go 0, 2, 4, 6, 8, then repeat.",
    note_lines=[
        "SAY:",
        "- Yesterday we counted up in eights. Today we count back from 80.",
        "- 80 take away 8. There are no ones, so 1 ten becomes 10 ones.",
        "- 10 ones take away 8 is 2. 7 tens are left. 72.",
        "- Keep going back: 64, 56, 48, all the way to 8.",
        "",
        "DO:",
        "- Choral count each box as it appears: everyone, together, on three.",
        "",
        "CLICK 1 - 80 and 72, and the rename.",
        "CLICK 2 - 64, 56, 48.",
        "CLICK 3 - the rest of the sequence to 8.",
        "CLICK 4 - the pattern in the ones digits.",
        "",
        "TEACHER NOTES:",
        "Counting back is the same rename as today's subtraction: 1 ten becomes",
        "10 ones. Point that out - it is the bridge into the lesson.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Past 80",
    icon_name="whiteboard",
    items=[80, 88, None, 104, 112, None, 128, None, 144, 152],
    step_text="+8",
    prompt="Keep counting in eights past 80. Write the three missing numbers.",
    steps=[
        {"fill": [(2, "96")], "flag": 2,
         "text": "88 + 8: 8 ones + 8 ones is 16 ones. Rename 10 ones as 1 ten: 96."},
        {"fill": [(5, "120")], "text": "112 + 8 = 120. The ones make exactly 10."},
        {"fill": [(7, "136")], "text": "128 + 8 = 136. Rename again."},
    ],
    rule="The pattern keeps going past 100: 104 is 13 eights.",
    note_lines=[
        "SAY:",
        "- Your turn. Count on in eights past 80 and fill the three red boxes.",
        "- The jump is still plus 8, even past 100.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 96, 120 and 136.",
        "",
        "CLICK 1 - 96, and the rename.",
        "CLICK 2 - 120.",
        "CLICK 3 - 136.",
        "CLICK 4 - the pattern past 100.",
        "",
        "WATCH FOR:",
        "- Boards showing 1120 or 12. Ask: how many tens is 112 + 8?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 8",
    worked=dict(
        items=[168, 176, 184, None, None],
        step_text="+8",
        answers={3: "192", 4: "200"},
        caption="168, 176, 184, 192, 200",
        hints=[
            "First, find the jump: 176 - 168 = 8.",
            "Next, add the jump to the last number.",
            "Then, check the ones pattern: 8, 6, 4, 2, 0.",
        ],
    ),
    questions=[
        ("80, 72, 64, __, __", "56, 48"),
        ("88, 96, __, __", "104, 112"),
        ("40, __, 24, __, 8", "32, 16"),
        ("112, 120, __, __", "128, 136"),
        ("160, 152, __, __", "144, 136"),
        ("Is 100 a multiple of 8?", "No: 96, then 104."),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Some go up, some go back. Find the jump first.",
        "- Number 6 is a thinking one. Count in eights and see if you land on 100.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Numbers 3 and 5 count back. Number 5 starts at 160 (20 eights).",
    ],
)


# ======================================================================================
# Launch - not enough ones
# ======================================================================================

def launch(prs):
    def draw(sl):
        first = {}

        def start():
            first["p"] = VA.mab(sl, 1.00, 2.45, 0, 5, 2, label="52: 5 tens, 2 ones")
        shapes = capture(sl, start)
        rod_x = 1.00
        return [
            shapes + [textbox(sl, 4.10, 2.45, 8.40, 1.10,
                              ["Take away 27. Ones first:",
                               "2 ones take away 7 ones?"],
                              size=22, bold=True, color=CHALK)],
            capture(sl, lambda: [
                VA.ring(sl, rod_x + 0.07, 3.00, 0.42, 1.36, color=RED),
                textbox(sl, 4.10, 3.60, 8.40, 0.50,
                        "Not enough ones. Rename 1 ten as 10 ones.", size=21,
                        bold=True, color=RED)]),
            capture(sl, lambda: [VA.mab(sl, 1.00, 4.55, 0, 4, 12,
                                        label="Same amount: 4 tens, 12 ones")]
                    + V.rule_banner(sl, 4.85, 4.70, 7.80,
                                    "12 ones - 7 ones = 5.  4 tens - 2 tens = 2.",
                                    size=20, h=0.62)),
            capture(sl, lambda: V.answer_banner(sl, 4.85, 5.55, 7.80,
                                                "52 - 27 = 25", size=28, h=0.66)),
        ]

    return built(
        prs, "Not Enough Ones", "materials", draw,
        [
            "SAY:",
            "- Here is 52: 5 tens and 2 ones. I need to take away 27.",
            "- Ones first. 2 ones take away 7 ones? I cannot - there are not enough.",
            "- So I rename. 1 ten becomes 10 ones. Now I have 4 tens and 12 ones.",
            "- It is still 52. Same amount, new names.",
            "- 12 ones take away 7 is 5. 4 tens take away 2 tens is 2. 25.",
            "- Turn and tell: what did we do when there were not enough ones?",
            "",
            "DO:",
            "- Do it with real MAB as the slide builds: unsnap or trade a rod for",
            "  10 cubes.",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - 52 in blocks, and the problem.",
            "CLICK 2 - not enough ones: rename a ten.",
            "CLICK 3 - 4 tens and 12 ones, and the take-away.",
            "CLICK 4 - the answer.",
            "",
            "TEACHER NOTES:",
            "52 - 27 is Level 2 (VC2M2N04), so every student can stand on it.",
            "Yesterday 10 ones became 1 ten. Today 1 ten becomes 10 ones - the same",
            "rename, run backwards.",
        ],
        prompt="52 - 27. What do the blocks show?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def _diff_bars(sl, x, y, w, size=20, h=0.48):
    """Two bars, 453 and 128, with the gap between them labelled the difference."""
    big_bar = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    big_bar.fill.solid()
    big_bar.fill.fore_color.rgb = BLUE
    big_bar.line.fill.background()
    textbox(sl, x, y, w, h, "453", size=size, bold=True, color=VA.WHITE,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    small_w = w * 128 / 453.0
    small = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y + h + 0.12, small_w, h)
    small.fill.solid()
    small.fill.fore_color.rgb = ORANGE
    small.line.fill.background()
    textbox(sl, x, y + h + 0.12, small_w, h, "128", size=size, bold=True,
            color=VA.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    gap = add_shape(sl, MSO_SHAPE.RECTANGLE, x + small_w, y + h + 0.12, w - small_w, h)
    gap.fill.background()
    gap.line.color.rgb = RED
    gap.line.width = VA.Pt(2.0)
    gap.line.dash_style = 4
    textbox(sl, x + small_w, y + h + 0.12, w - small_w, h, "325", size=size,
            bold=True, color=RED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    textbox(sl, x + small_w, y + 2 * h + 0.16, w - small_w, 0.34, "the difference",
            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_difference(sl, cx, top, cw, ch):
    _diff_bars(sl, cx - 1.90, top + 0.40, 3.80, size=18, h=0.46)
    textbox(sl, cx - 2.10, top + 1.85, 4.20, 0.40, "453 - 128 = 325", size=20,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_inverse(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.10, top + 0.30, 4.20, 0.50, "453 - 128 = 325", size=24,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    arrow = add_shape(sl, MSO_SHAPE.UP_DOWN_ARROW, cx - 0.17, top + 0.86, 0.34, 0.66)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = GREEN
    arrow.line.fill.background()
    textbox(sl, cx + 0.30, top + 0.98, 1.70, 0.40, "undo it", size=15, bold=True,
            color=GREEN)
    textbox(sl, cx - 2.10, top + 1.58, 4.20, 0.50, "325 + 128 = 453", size=24,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Difference. How much bigger one number is than another.",
    "- Inverse. The opposite operation - adding undoes taking away.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "Inverse is the checking habit for today: every subtraction is checked by",
    "adding (VC2M4A01).",
]


def vocab_difference(prs):
    def example(sl, x, y, w, h):
        _diff_bars(sl, x + 0.35, y + 0.20, 4.60)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.30, 5.10, 0.70, "453 + 128 = 581", size=32,
                bold=True, color=RED)
        textbox(sl, x + 0.10, y + 1.15, 5.10, 0.90,
                ["That is the total of both numbers,", "not the gap between them."],
                size=18, color=CHALK)

    return vocab_card(
        prs, "Difference",
        "How much more one number is than another. We find it by subtracting.",
        ["453 is 325 more than 128.", "The difference is 325."],
        ["Adding gives the total.", "It does not find the gap."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Difference. Say it with me.",
            "- The difference is the gap between two numbers. 453 is 325 more than",
            "  128. We find it by taking away.",
            "- Non-example: 581 is what we get when we add. That is the total, not",
            "  the gap.",
            "",
            "DO:",
            "- Hold two hands apart for the two bars and point at the gap.",
            "",
            "WATCH FOR:",
            "- Students who hear find the difference and add. Point to the gap.",
        ])


def vocab_inverse(prs):
    def example(sl, x, y, w, h):
        mini_set_out(sl, x + 0.70, y + 0.02, ["3", "2", "5"], ["1", "2", "8"], "+",
                     above={1: "1"}, answer=["4", "5", "3"], scale=0.60)
        textbox(sl, x + 3.05, y + 0.20, 2.25, 1.90,
                ["Check", "453 - 128 = 325", "by adding:", "325 + 128 = 453.",
                 "It matches!"], size=15, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.30, 5.10, 0.60, "453 - 128 = 325", size=30,
                bold=True, color=CHALK)
        textbox(sl, x + 0.10, y + 1.05, 5.10, 0.60, "Check: 325 - 128 = 197", size=26,
                bold=True, color=RED)
        textbox(sl, x + 0.10, y + 1.75, 5.10, 0.40,
                "Taking away again does not undo it.", size=17, color=CHALK)

    return vocab_card(
        prs, "Inverse",
        "The opposite operation. It undoes what was done: adding undoes taking away.",
        ["Check a subtraction by adding.", "You should get the top number."],
        ["Subtracting again is not", "the inverse."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Inverse. Say it with me.",
            "- Adding is the inverse of taking away. It undoes it.",
            "- So to check 453 take away 128 is 325, we add 325 and 128. We should",
            "  get back to 453.",
            "- Non-example: taking away again does not undo anything.",
            "",
            "DO:",
            "- Act it out: three steps forward, three steps back.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember inverse from last week's algebra. We use it",
            "today as the check on every subtraction.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    return alg_slide(
        prs, "I Do: One Rename", "teacher",
        ["4", "5", "3"], ["1", "2", "8"], "-",
        [
            {"ring": 2, "text": "Ones first. 3 ones take away 8 ones? Not enough."},
            {"strike": [1], "above": {1: "4", 2: "13"},
             "flag": "1 ten becomes 10 ones",
             "text": "Rename 1 ten as 10 ones. 4 tens are left. 13 ones."},
            {"ans": (2, "5"), "text": "13 ones - 8 ones = 5 ones."},
            {"ring": 1, "ans": (1, "2"), "text": "Tens: 4 tens - 2 tens = 2 tens."},
            {"ring": 0, "ans": (0, "3"),
             "text": "Hundreds: 4 hundreds - 1 hundred = 3 hundreds."},
        ],
        "= 325.  Check: 325 + 128 = 453",
        [
            "SAY:",
            "- Watch me. 453 take away 128.",
            "- I line up the places and start in the ones. 3 take away 8? Not",
            "  enough ones.",
            "- So I rename. I cross out the 5 tens and write 4. 1 ten became 10",
            "  ones, so now there are 13 ones.",
            "- 13 take away 8 is 5. Tens: 4 take away 2 is 2. Hundreds: 4 take",
            "  away 1 is 3. 325.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is the top digit big enough? 3 is smaller than 8 - no, so I rename.",
            "- Where does the ten come from? The tens next door. That column goes",
            "  down by 1.",
            "- Check it: 325 add 128 is 453. It matches.",
            "",
            "DO:",
            "- Trade a rod for 10 cubes with real MAB at click 2.",
            "",
            "CHECK (mid-model): before click 2 - thumbs, voices off: are 3 ones enough to take away 8? Expect thumbs down.",
            "",
            "CLICK 1 - the ones: not enough.",
            "CLICK 2 - rename 1 ten as 10 ones.",
            "CLICK 3 - the ones answer.",
            "CLICK 4 - the tens.",
            "CLICK 5 - the hundreds.",
            "CLICK 6 - the answer and the check by adding.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. Say rename, never borrow - the ten is not given",
            "back, it changes into 10 ones.",
        ],
        prompt="453 - 128. Line up, then start in the ones.",
        answer_size=22,
    )


def i_do_2(prs):
    return alg_slide(
        prs, "I Do: Rename Twice", "teacher",
        ["5", "2", "4"], ["2", "6", "7"], "-",
        [
            {"ring": 2, "strike": [1], "above": {1: "1", 2: "14"},
             "flag": "1 ten becomes 10 ones",
             "text": "4 ones - 7? Not enough. Rename 1 ten: 14 ones, 1 ten left."},
            {"ans": (2, "7"), "text": "14 ones - 7 ones = 7 ones."},
            {"ring": 1, "strike": [0], "astrike": [(1, 0)],
             "above": {1: (1, "11"), 0: "4"}, "flag": "1 hundred becomes 10 tens",
             "text": "1 ten - 6? Not enough. Rename 1 hundred: 11 tens, 4 hundreds."},
            {"ans": (1, "5"), "text": "11 tens - 6 tens = 5 tens."},
            {"ring": 0, "ans": (0, "2"),
             "text": "Hundreds: 4 hundreds - 2 hundreds = 2 hundreds."},
        ],
        "= 257.  Check: 257 + 267 = 524",
        [
            "SAY:",
            "- This time two columns are short. Watch me. 524 take away 267.",
            "- Ones: 4 take away 7? Not enough. Rename 1 ten: 14 ones, 1 ten left.",
            "- 14 take away 7 is 7.",
            "- Tens: now there is only 1 ten. 1 take away 6? Not enough again.",
            "- Rename 1 hundred as 10 tens. 1 ten and 10 more is 11 tens. 4",
            "  hundreds are left.",
            "- 11 take away 6 is 5. Hundreds: 4 take away 2 is 2. 257.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- After the first rename the tens digit changed. I must use the new",
            "  one, 1, not the old 2.",
            "- Check it: 257 add 267 is 524. It matches.",
            "",
            "DO:",
            "- Point at the crossed-out digits each time you use a column.",
            "",
            "CHECK (mid-model): before click 3 - boards: after the first rename, how many tens are left? Expect 1.",
            "",
            "CLICK 1 - the ones: rename 1 ten.",
            "CLICK 2 - the ones answer.",
            "CLICK 3 - the tens: rename 1 hundred.",
            "CLICK 4 - the tens answer.",
            "CLICK 5 - the hundreds.",
            "CLICK 6 - the answer and the check by adding.",
            "",
            "TEACHER NOTES:",
            "Success criterion 3. The 1 above the tens is crossed out and becomes",
            "11 - that is the second rename stacked above the first.",
        ],
        prompt="524 - 267. Two columns are too small.",
        answer_size=22,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "345"), ("B", "335"), ("C", "591"), ("D", "325")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "B - 463 - 128 = 335",
                                      size=24, h=0.62)),
            capture(sl, lambda: mini_set_out(
                sl, 9.30, 3.40, ["4", "6", "3"], ["1", "2", "8"], "-",
                above={1: "5", 2: "13"}, strikes=(1,), answer=["3", "3", "5"],
                scale=0.55)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["3 - 8? Rename 1 ten: 13 - 8 = 5.",
                            "5 tens - 2 tens = 3 tens."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "463 - 128 = ?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Taking the smaller digit from the bigger",
        "Students who choose A see 3 and 8 and do 8 - 3 = 5, because the bigger "
        "digit feels like it should go first. But the 8 is being taken away from "
        "the 3. The top number always goes first - so rename a ten. C adds instead.",
        [
            "SAY:",
            "- 463 take away 128. Which answer is right?",
            "- Set it out first. Is the top ones digit big enough?",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the set-out, with the rename.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        VA.mab(sl, 0.95, 2.45, 0, 5, 2, label="5 tens, 2 ones")
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, 3.30, 2.85, 1.00, 0.34)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = RED
        arrow.line.fill.background()
        textbox(sl, 2.85, 2.38, 1.90, 0.36, "rename 1 ten", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        VA.mab(sl, 4.60, 2.45, 0, 4, 12, label="4 tens, 12 ones")
        mini_set_out(sl, 9.30, 2.15, ["", "5", "2"], ["", "2", "7"], "-",
                     above={1: "4", 2: "12"}, strikes=(1,), answer=["", "2", "5"],
                     scale=0.62)
        textbox(sl, 0.95, 4.25, 7.80, 1.60,
                ["2 ones take away 7? Not enough.",
                 "Rename 1 ten: 4 tens and 12 ones. Still 52.",
                 "12 - 7 = 5 ones.  4 - 2 = 2 tens."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "52 - 27 = 25", size=26, h=0.66)

    return reteach(
        prs, "Rename 1 Ten",
        "Use blocks. When there are not enough ones, swap 1 ten for 10 ones.",
        draw,
        [
            "SAY:",
            "- 52 is 5 tens and 2 ones. We take away 27.",
            "- 2 ones take away 7? Not enough. Swap 1 ten for 10 ones.",
            "- Now 4 tens and 12 ones - still 52. 12 take away 7 is 5.",
            "- 4 tens take away 2 tens is 2 tens. 25.",
            "",
            "DO:",
            "- Every student builds 52 with MAB and makes the swap.",
            "- Try next on boards: 61 - 38. Expect 23.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return alg_slide(
        prs, "We Do: The Concert", "turntalk",
        ["6", "3", "2"], ["2", "7", "5"], "-",
        [
            {"ring": 2, "strike": [1], "above": {1: "2", 2: "12"}, "ans": (2, "7"),
             "flag": "1 ten becomes 10 ones",
             "text": "I do the ones: 2 - 5? Rename 1 ten. 12 - 5 = 7."},
            {"ring": 1, "text": "Boards: the tens. 2 tens - 7 tens? What do we do?"},
            {"strike": [0], "astrike": [(1, 0)], "above": {1: (1, "12"), 0: "5"},
             "ans": (1, "5"), "flag": "1 hundred becomes 10 tens",
             "text": "Rename 1 hundred: 12 tens - 7 tens = 5 tens."},
            {"ring": 0, "text": "Boards again: the hundreds."},
            {"ans": (0, "3"), "text": "5 hundreds - 2 hundreds = 3 hundreds."},
        ],
        "357 stay.  Check: 357 + 275 = 632",
        [
            "SAY:",
            "- 632 people are at a concert. 275 leave at half time. How many stay?",
            "- Turn and tell: add or take away? Take away - people are leaving.",
            "- I will do the ones. 2 take away 5? Rename 1 ten. 12 take away 5 is 7.",
            "- Your turn: the tens on your board. 2 tens take away 7 tens - what do",
            "  we do? Write it... chin it... show me.",
            "- Now the hundreds. Write it... chin it... show me.",
            "",
            "DO:",
            "- After the tens, cold call: How do you know it is 12 tens? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... tens because ...",
            "",
            "CLICK 1 - the ones, done by the teacher.",
            "CLICK 2 - students work the tens.",
            "CLICK 3 - the tens rename and answer.",
            "CLICK 4 - students work the hundreds.",
            "CLICK 5 - the hundreds answer.",
            "CLICK 6 - the answer and the check by adding.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher does the first column, students do",
            "the rest. If boards show 457, the student renamed but did not cross out",
            "the 6 - point at the hundreds column: 5 - 2 = 3.",
        ],
        prompt="632 people are at a concert. 275 leave at half time. How many stay?",
        answer_size=22,
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "426"), ("B", "474"), ("C", "374"), ("D", "384")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        return [
            capture(sl, lambda: [ring(sl, centres[2][0], centres[2][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "C - 542 - 168 = 374",
                                      size=24, h=0.62)),
            capture(sl, lambda: mini_set_out(
                sl, 9.30, 3.40, ["5", "4", "2"], ["1", "6", "8"], "-",
                above={2: "12", 1: "13", 0: "4"}, strikes=(0, 1),
                answer=["3", "7", "4"], scale=0.55)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["12 - 8 = 4.  13 - 6 = 7.",
                            "The 5 hundreds became 4: 4 - 1 = 3."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "542 - 168 = ?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Renaming, but not changing the column it came from",
        "Students who choose B rename 1 hundred into the tens but forget to cross "
        "out the 5 and write 4. The hundred has moved into the tens, so only 4 "
        "hundreds are left. A takes smaller from bigger; D forgets the tens went "
        "down to 3.",
        [
            "SAY:",
            "- 542 take away 168. Which answer is right?",
            "- Think: how many columns need a rename?",
            "- Set it out first. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the set-out, with both renames.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose C: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        VA.mab(sl, 0.95, 2.45, 1, 3, 4, label="1 hundred, 3 tens, 4 ones")
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, 4.10, 2.85, 1.00, 0.34)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = RED
        arrow.line.fill.background()
        textbox(sl, 3.80, 2.38, 1.60, 0.36, "rename", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        VA.mab(sl, 5.40, 2.45, 0, 13, 4, label="13 tens, 4 ones")
        mini_set_out(sl, 10.30, 2.15, ["1", "3", "4"], ["", "5", "2"], "-",
                     above={0: "0", 1: "13"}, strikes=(0,), answer=["", "8", "2"],
                     scale=0.55)
        textbox(sl, 0.95, 4.25, 8.60, 1.60,
                ["134 - 52. Ones: 4 - 2 = 2.",
                 "Tens: 3 - 5? Not enough. Rename 1 hundred as 10 tens: 13 tens.",
                 "13 tens - 5 tens = 8 tens."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "134 - 52 = 82", size=26, h=0.66)

    return reteach(
        prs, "Rename 1 Hundred",
        "1 hundred becomes 10 tens - the same move as 1 ten becoming 10 ones.",
        draw,
        [
            "SAY:",
            "- 134 take away 52. Ones: 4 take away 2 is 2.",
            "- Tens: 3 take away 5? Not enough tens.",
            "- Swap the hundred flat for 10 rods. Now there are 13 tens.",
            "- 13 tens take away 5 tens is 8 tens. 82.",
            "",
            "DO:",
            "- Students trade a flat for 10 rods with real MAB.",
            "- Try next on boards: 125 - 63. Expect 62.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

EX_SCALE = 0.48


def _example(top, bottom, answer, above, strikes, lines, headers=VA.HEADS):
    def draw(sl, x, y, w, h):
        mini_set_out(sl, x + 0.36, y, top, bottom, "-", answer=answer, above=above,
                     strikes=strikes, scale=EX_SCALE, headers=headers)
        textbox(sl, x + 2.02, y + 0.10, w - 2.02, h - 0.10, lines, size=13,
                bold=True, color=CHALK, space_after=3)
    return draw


PART = {"ex_h": 2.05, "q_size": 20, "a_size": 20, "a_dy": 0.0, "a_dx": 2.25}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, line up tens and ones.", "Next, ones: enough? Rename?",
                "Then, take away the tens."],
         worked=_example(["5", "2"], ["2", "7"], ["2", "5"], {0: "4", 1: "12"}, (0,),
                         ["2 - 7? Rename", "1 ten.", "12 - 7 = 5", "4 - 2 = 2"],
                         headers=["T", "O"]),
         questions=[("68 - 25", "= 43"), ("54 - 28", "= 26"), ("71 - 46", "= 25")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, line up the places.", "Next, ones: enough? Rename?",
                "Then, tens and hundreds."],
         worked=_example(["4", "5", "3"], ["1", "2", "8"], ["3", "2", "5"],
                         {1: "4", 2: "13"}, (1,),
                         ["3 - 8? Rename", "1 ten.", "13 - 8 = 5", "4 - 2, 4 - 1"]),
         questions=[("364 - 137", "= 227"), ("582 - 245", "= 337"),
                    ("427 - 153", "= 274")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, rename a ten if needed.", "Next, rename a hundred?",
                "Then, check by adding."],
         worked=_example(["5", "2", "4"], ["2", "6", "7"], ["2", "5", "7"],
                         {2: "14", 1: "11", 0: "4"}, (0, 1),
                         ["14 - 7 = 7", "11 - 6 = 5", "4 - 2 = 2", "257 + 267 = 524"]),
         questions=[("432 - 175", "= 257"), ("621 - 384", "= 237"),
                    ("853 - 476", "= 377")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Subtract in Columns", YOU_DO_PARTS,
        top_line="Work in your grid book. Start with Part 1. One digit in each square.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Each part has its own example. Copy the set-out, and cross out the",
            "  digit you rename from.",
            "- Part 2 renames once. Part 3 renames twice, then checks by adding.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 1 or B in Hinge 2.",
            "- MAB on the tables for anyone who needs to build it.",
            "- Print the Enabling Scaffold for anyone who needs the columns drawn.",
            "- Feedback names the step: You crossed out the 5 and wrote 4 - that is",
            "  why your hundreds are right.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same order.",
            "Part 1: (a) 43  (b) 26  (c) 25.",
            "Part 2: (d) 227  (e) 337  (f) 274 - (f) renames a hundred, not a ten.",
            "Part 3: (g) 257  (h) 237  (i) 377.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (f) 427 - 153: students who write 334 took 2 from 5 in the tens.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    mini_set_out(sl, x + 0.50, y + 0.05, ["6", "1", "2"], ["3", "8", "9"], "-",
                 above={2: "12", 1: "10", 0: "5"}, strikes=(0, 1),
                 answer=["2", "2", "3"], scale=0.62)
    textbox(sl, x + 3.05, y + 0.10, w - 3.05, 2.40,
            ["Estimate first:", "600 - 400 = 200", "", "Exact: 223.",
             "Check: 223 + 389", "= 612. Yes!"], size=15, bold=True, color=CHALK)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, estimate: round each number.",
         "Next, subtract in columns. Rename as needed.",
         "Then, check by adding. Is it close?"],
        _ex_extension,
        [
            ("A shop had $905. It spent $368 on stock and $147 on rent. How much is "
             "left? Estimate first.",
             "$390 left  ($905 - $368 = $537, $537 - $147 = $390)"),
            ("Is 734 - 287 = 557 reasonable? Estimate, then fix it.",
             "No. About 700 - 300 = 400. It is 447."),
            ("Find the missing digit:  6_2 - 248 = 384",
             "3, because 384 + 248 = 632"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Estimate first, every time. Then check by adding.",
            "- Question (j) has two steps. Question (l) uses the inverse to find a",
            "  missing digit.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these problems on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 390 dollars - 905 has no tens, so rename 1",
            "hundred as 10 tens first, then 1 ten as 10 ones. (k) No - 447; 557 is",
            "far from the estimate of 400. (l) 3.",
            "Level 5 descriptors VC2M5N08 (reasonableness) and VC2M5N09 (financial",
            "contexts).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (j), students who stop after one subtraction. There are two costs.",
        ],
        blurb="Level 5: estimate",
        worked_heading="Worked example - estimate, subtract, check",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Number: Subtract in Columns and Rename",
    header_notes=[
        "SAY:",
        "- Yesterday we added in columns. Today we subtract.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 4, Session 2 of 4. The rename runs backwards: 1 ten becomes",
        "10 ones. Every subtraction is checked by adding (VC2M4A01).",
        "Have MAB on the front bench and a tub per pair.",
        "",
        "PRIOR KNOWLEDGE: Session 1 column adding, and taking away 2-digit",
        "numbers. Use the exit ticket from Session 1 to group students today.",
        "",
        "DECISION POINTS: Hinge 1 (smaller from bigger), Hinge 2 (two renames),",
        "Exit Ticket.",
    ],
    review_focus="Pattern Rules That Multiply",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Algebra from last week.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval, then a Do Now on yesterday's adding. About 5 minutes;",
        "the Do Now is optional if time is short.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Not Enough Ones",
    launch_materials="Base-ten blocks (MAB) and a place mat per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch, open your tubs and build it with me.",
        "",
        "DO:",
        "- Set out 52 in MAB before the lesson: 5 rods and 2 cubes.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 2)),
    intention="We are learning to subtract 3-digit numbers in columns and rename "
              "when a top digit is too small.",
    criteria=["subtract 2-digit numbers in columns, like 52 - 27.",
              "rename 1 ten as 10 ones, like 453 - 128.",
              "rename in two columns and check by adding, like 524 - 267."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: shops, scores and money need taking away with big numbers.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (two-digit subtracting), so it is in reach",
        "for everyone. The third adds the second rename and the inverse check.",
    ],
    word_a="Difference",
    word_b="Inverse",
    mini_a=mini_difference,
    mini_b=mini_inverse,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_difference,
    vocab_b=vocab_inverse,
    explore_title="Subtract in Columns and Rename",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Practice sheet has the same questions as the first Your Turn",
        "  slide, with the columns drawn and room to work. Print it only if your",
        "  class needs paper. Click the link to open it.",
        "- Print the Enabling Scaffold before the lesson for students who need",
        "  the columns already drawn.",
        "- Keep MAB on the tables.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show your set-out.",
    exit_questions=("725 - 348",
                    "Ben says 451 - 236 = 225. Check by adding. Is he right?"),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Set out question 1 in columns. For question 2, check Ben by adding.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 377 (two renames). Ben is wrong: 225 + 236 = 461, not 451. He",
        "took the smaller digit from the bigger in the ones. It is 215.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Ben need the",
        "  re-teach slides before Session 3.",
        "",
        "SORT THE BOARDS for next session:",
        "- Both right: start Your Turn at Part 2.",
        "- Question 1 right only: Part 2 with the worked example, check in first.",
        "- Neither: Part 1 with the Enabling Scaffold and blocks; re-teach first.",
    ],
    reflect_criteria=["I can subtract 2-digit numbers in columns.",
                      "I can rename 1 ten as 10 ones.",
                      "I can rename twice and check by adding."],
    reflect_question="Turn and talk: how is renaming in subtraction like renaming "
                     "in addition? What will you check next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how is today's rename like yesterday's?",
        "  What will you check next time you subtract?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: it is the same swap of 1 for 10, run the other way.",
        "Tomorrow we use renaming to multiply.",
    ],
)
