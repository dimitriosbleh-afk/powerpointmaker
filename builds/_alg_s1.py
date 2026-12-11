"""
Session 1 - Addition and Subtraction Undo Each Other (Year 3/4, Term 4 Week 3).

Core: VC2M3A01 - addition and subtraction as inverse operations, used to
partition numbers and find unknown values; VC2M4A01 - unknowns in addition and
subtraction equations; VC2M3A02 - mental strategies with larger numbers.

Floor: VC2M2A02 - addition facts to 20 and their related subtraction facts
(8 + 7 = 15, so 15 - 7 = 8). Ceiling: VC2M5A01 - the same inverse idea for
multiplication and division, as a fact family.

The session turns on one question: is the missing number a part or the whole?
A missing part means subtract; a missing whole means add. Both hinges check it.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture, numbox,
    number_line, step_chip, textbox,
)
import _alg_vis as AL
import _frac_vis as V
from _alg_vis import arrow, big, step_at
from _alg_common import (
    do_now, organiser,
    built, hinge, reteach, review_slide, vocab_card, you_do_extension,
    you_do_parts,
)

BOX = AL.BOX


# ======================================================================================
# Daily Review - place value: partition into thousands, hundreds, tens and ones
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Partition Numbers",
        "Write each number in parts, or put the parts back together.",
        [
            {"q": "Partition 548", "a": "500 + 40 + 8"},
            {"q": "Partition 3452", "a": "3000 + 400 + 50 + 2"},
            {"q": "6000 + 200 + 9 = ?", "a": "6209"},
            {"q": "Partition 25 318", "a": "20 000 + 5000 + 300 + 10 + 8"},
        ],
        [
            "SAY:",
            "- Daily Review. Place value from last week.",
            "- Partition means break the number into the value of each digit.",
            "- Number 3 goes the other way: put the parts back together.",
            "- Write each one on your whiteboard.",
            "",
            "DO:",
            "- About 30 seconds per question, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Number 3 has no tens. Look for boards that say 629 - the zero is",
            "holding the tens place open.",
            "",
            "WATCH FOR:",
            "- Number 4 goes beyond ten thousand. The 2 is worth 20 000, not",
            "  2000.",
        ],
        question_size=24,
        answer_size=22,
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 3 and 4
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 3 and 4"

FLUENCY_MODEL = dict(
    title="I Do: Counting in Threes",
    icon_name="teacher",
    prompt="Watch the ones digits. What do you notice?",
    items=[3, 6, 9, 12, 15, 18, 21, 24, 27, 30],
    step_text="+3",
    steps=[
        {"show": [0, 1, 2], "text": "Start at 3. Add 3 each time: 3, 6, 9."},
        {"show": [3], "flag": 3,
         "text": "9 + 3 is 12 ones. Rename: 10 ones become 1 ten, so we write 12."},
        {"show": [4, 5, 6, 7, 8, 9],
         "text": "Keep adding 3: 15, 18, 21, 24, 27, 30."},
    ],
    rule="Pattern: the ones digits go 3, 6, 9, 2, 5, 8, 1, 4, 7, 0.",
    note_lines=[
        "SAY:",
        "- These are the multiples of 3. Count with me.",
        "- 3, 6, 9. Now 9 and 3 more is 12 ones.",
        "- 12 ones is too many for the ones place. 10 ones become 1 ten.",
        "- Keep going all the way to 30.",
        "- Look at the ones digits. What pattern do you see?",
        "",
        "DO:",
        "- Choral count each box as it appears.",
        "",
        "CLICK 1 - the first three multiples.",
        "CLICK 2 - 12, and the rename.",
        "CLICK 3 - the rest of the sequence to 30.",
        "CLICK 4 - the pattern in the ones digits.",
        "",
        "TEACHER NOTES:",
        "The ones digits run through every digit once before 30. That is why",
        "3s feel harder than 2s, 5s or 10s - there is no short repeat.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 4",
    icon_name="whiteboard",
    items=[4, 8, None, 16, 20, None, 28, None, 36, 40],
    step_text="+4",
    prompt="Write the three missing numbers on your whiteboard.",
    steps=[
        {"fill": [(2, "12")], "flag": 2,
         "text": "8 + 4 is 12 ones. Rename 10 ones as 1 ten: 12."},
        {"fill": [(5, "24")], "text": "20 + 4 = 24."},
        {"fill": [(7, "32")],
         "text": "28 + 4 = 32. The ones went past 9 again, so we rename."},
    ],
    rule="Pattern: multiples of 4 are always even. The ones go 4, 8, 2, 6, 0.",
    note_lines=[
        "SAY:",
        "- Your turn. Count in fours and fill the three red boxes.",
        "- Find the jump first. Every jump is plus 4.",
        "- Boards up when you have all three.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 12, 24 and 32.",
        "",
        "CLICK 1 - 12, and the rename.",
        "CLICK 2 - 24.",
        "CLICK 3 - 32.",
        "BEFORE CLICK 4 - boards: what do you notice about the ones "
        "digits?",
        "CLICK 4 - the pattern.",
        "",
        "WATCH FOR:",
        "- Boards showing 22 instead of 32. That student added 4 to the ones",
        "  and forgot that 8 and 4 ones makes a new ten.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 3 and 4",
    worked=dict(
        items=[15, 18, 21, None, None],
        step_text="+3",
        answers={3: "24", 4: "27"},
        caption="15, 18, 21, 24, 27",
        hints=[
            "First, find the jump: 18 - 15 = 3.",
            "Next, add the jump to the last number.",
            "Then, check the jump is the same every time.",
        ],
    ),
    questions=[
        ("3, 6, 9, __, __", "12, 15"),
        ("4, 8, 12, __, __", "16, 20"),
        ("18, 21, __, 27, __", "24, 30"),
        ("28, 32, __, __, 44", "36, 40"),
        ("33, 36, __, __, 45", "39, 42"),
        ("Is 38 a multiple of 4?", "No. 36, 40 - it is skipped."),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Find the jump first, then keep it the same.",
        "- Number 6 is a thinking one. Count in fours and see if you land on 38.",
        "",
        "DO:",
        "- 6 to 8 minutes. Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Numbers 4 and 5 have a gap in the middle. Students must use the jump in",
        "both directions to check.",
    ],
)


# ======================================================================================
# Launch - what went into the machine?
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: [
                numbox(sl, 1.20, 2.60, BOX, w=1.50, h=1.10, size=44, color=RED,
                       line=RED, line_w=2.5),
                arrow(sl, 2.90, 2.94, 1.30),
                V.rule_banner(sl, 4.40, 2.50, 3.20, "+ 8", size=40, h=1.30)[0],
                arrow(sl, 7.80, 2.94, 1.30),
                numbox(sl, 9.30, 2.60, "24", w=1.50, h=1.10, size=44),
            ]),
            capture(sl, lambda: [
                arrow(sl, 2.20, 4.20, 7.80, h=0.50, left=True, colour=GREEN),
                textbox(sl, 4.40, 4.78, 3.20, 0.50, "undo it:  - 8", size=24,
                        bold=True, color=GREEN, align=PP_ALIGN.CENTER),
            ]),
            capture(sl, lambda: V.answer_banner(
                sl, 1.20, 5.45, 5.60, "24 - 8 = 16", size=30, h=0.72)),
            capture(sl, lambda: V.rule_banner(
                sl, 7.10, 5.45, 4.90, "Check: 16 + 8 = 24", size=24,
                h=0.72) + V.rule_banner(
                sl, 1.20, 6.30, 10.80, "Subtraction undoes addition.", size=22,
                h=0.58, colour=CHALK)),
        ]

    return built(
        prs, "What Went Into the Machine?", "materials", draw,
        [
            "SAY:",
            "- A number went into this machine. The machine added 8.",
            "- 24 came out. What number went in?",
            "- To find out, we run the machine backwards. We undo it.",
            "- Adding 8 is undone by taking away 8. 24 take away 8 is 16.",
            "- Check: 16 and 8 more is 24. It works.",
            "",
            "DO:",
            "- Build 24 with connecting cubes. Snap off 8 as you say undo it.",
            "- Ask: why did we take away when the machine adds?",
            "",
            "CLICK 1 - the machine.",
            "CLICK 2 - running it backwards.",
            "CLICK 3 - the answer.",
            "CLICK 4 - the check, and the big idea.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember fact families from earlier years; if this",
            "feels new, that is okay - we build it together.",
            "The VC2.0 elaborations suggest additive patterns on Country/Place and",
            "First Nations stories showing addition and subtraction as inverses. If",
            "your school has a local Koorie example from a respected source (ask",
            "your Koorie Engagement Support Officer), use it as this Launch.",
        ],
        prompt="A number went in. 8 was added. 24 came out.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def _undo_strip(sl, x, y, scale=1.0, back="- 8", back_colour=GREEN,
                end="16"):
    w, h = 0.95 * scale, 0.72 * scale
    size = int(26 * scale)
    numbox(sl, x, y, "16", w=w, h=h, size=size)
    arrow(sl, x + w + 0.08, y + h / 2 - 0.16, 0.86 * scale, h=0.32)
    textbox(sl, x + w, y - 0.40, 1.02 * scale, 0.36, "+ 8", size=max(15, size - 6),
            bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
    numbox(sl, x + w + 1.02 * scale, y, "24", w=w, h=h, size=size)
    bx = x + 2 * w + 1.10 * scale
    arrow(sl, bx, y + h / 2 - 0.16, 0.86 * scale, h=0.32, colour=back_colour)
    textbox(sl, bx - 0.08, y - 0.40, 1.02 * scale, 0.36, back, size=max(15, size - 6),
            bold=True, color=back_colour, align=PP_ALIGN.CENTER)
    numbox(sl, bx + 0.94 * scale, y, end, w=w, h=h, size=size,
           color=back_colour, line=back_colour)


def mini_inverse(sl, cx, top, cw, ch):
    _undo_strip(sl, cx - 1.85, top + 1.05, scale=0.75)


def mini_unknown(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.05, top + 0.90, 4.10, 0.80, "27 + %s = 63" % BOX, size=36,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Inverse. The opposite operation - it undoes what was done.",
    "- Unknown value. The missing number, shown with a box.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "",
    "TEACHER NOTES:",
    "Inverse is the word we use all week. Use it every time you undo an",
    "operation, today and in Session 3.",
]


def vocab_inverse(prs):
    def example(sl, x, y, w, h):
        _undo_strip(sl, x + 0.45, y + 0.85)

    def nonexample(sl, x, y, w, h):
        _undo_strip(sl, x + 0.45, y + 0.85, back="+ 8", back_colour=RED,
                    end="32")

    return vocab_card(
        prs, "Inverse",
        "The inverse is the opposite operation. It undoes what was done.",
        ["Add 8, then take away 8.", "You are back at 16."],
        ["Add 8, then add 8 again.", "That does not undo it. You get 32."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Inverse means the opposite operation. It undoes what was done.",
            "- Add 8, then take away 8. We are back where we started.",
            "- Non-example: add 8 and add 8 again. Did that undo it?",
            "- No. Only the opposite operation undoes it.",
            "",
            "DO:",
            "- Act it out: three steps forward, three steps back.",
            "",
            "TEACHER NOTES:",
            "Addition and subtraction are inverses. In Session 3 we meet the",
            "other pair: multiplication and division.",
        ],
    )


def vocab_unknown(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x, y + 0.70, w, 0.90, "27 + %s = 63" % BOX, size=44,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x, y + 0.70, w, 0.90, "27 + 36 = 63", size=44, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return vocab_card(
        prs, "Unknown value",
        "An unknown value is a missing number in a number sentence. We show it "
        "with a box.",
        ["The box stands for one number.", "Here the box is 36."],
        ["Nothing is missing here.", "Every number is known."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An unknown value is a missing number. We draw a box for it.",
            "- 27 plus the box equals 63. The box is hiding one number.",
            "- In the non-example every number is there. Nothing is unknown.",
            "",
            "DO:",
            "- Ask: what number could be hiding in the box? Take one guess, and",
            "  say we will find out how to work it out for sure.",
            "",
            "TEACHER NOTES:",
            "The box is one number, not any number. That matters in Session 2.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        parts = {}

        def bar():
            parts["bar"] = AL.ppw_bar(sl, 0.95, 2.40, 5.40, 24, 16, 8, h=0.64,
                                      size=26)
        shapes = capture(sl, bar)
        whole = parts["bar"]["whole"]
        rest = [s for s in shapes if s not in whole]
        return [
            whole + step_at(sl, 6.90, 2.30, 1, "The whole is 24."),
            rest + step_at(sl, 6.90, 3.15, 2, "The parts are 16 and 8."),
            capture(sl, lambda: AL.fact_lines(
                sl, 0.95, 4.00, 5.40, ["16 + 8 = 24", "8 + 16 = 24"], size=26))
            + step_at(sl, 6.90, 4.00, 3, "Join the parts to make the whole."),
            capture(sl, lambda: AL.fact_lines(
                sl, 0.95, 4.92, 5.40, ["24 - 8 = 16", "24 - 16 = 8"], size=26,
                color=GREEN))
            + step_at(sl, 6.90, 4.85, 4,
                      "Take one part from the whole. The other part is left."),
            capture(sl, lambda: V.rule_banner(
                sl, 0.95, 6.15, 11.45,
                "Same three numbers, four facts. This is a fact family.",
                size=21, h=0.66)),
        ]

    return built(
        prs, "One Bar, Four Facts", "teacher", draw,
        [
            "SAY:",
            "- Here is a bar. The whole bar is 24.",
            "- It is made of two parts, 16 and 8.",
            "- Join the parts: 16 plus 8 is 24. And 8 plus 16 is 24.",
            "- Now take a part away. 24 take away 8 leaves 16.",
            "- 24 take away 16 leaves 8. Same three numbers, four facts.",
            "",
            "DO:",
            "- Point at the bar each time you read a fact.",
            "",
            "CLICK 1 - the whole, with Step 1.",
            "CLICK 2 - the two parts, with Step 2.",
            "CLICK 3 - the two addition facts.",
            "CLICK 4 - the two subtraction facts.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Every subtraction fact starts with the whole. Say that out loud - it",
            "is the move students need for Part 1 of Your Turn.",
        ],
        prompt="16 and 8 make 24. How many facts can we write?",
    )


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.ppw_shapes(AL.ppw_bar(
                sl, 0.95, 2.32, 5.40, 63, 27, 36, hide="b", h=0.56, size=24)))
            + step_at(sl, 6.90, 2.30, 1,
                      "Draw the bar. 63 is the whole. 27 is one part."),
            capture(sl, lambda: big(sl, 0.95, 3.66, 5.40,
                                    "63 - 27 = %s" % BOX, size=30))
            + step_at(sl, 6.90, 3.15, 2,
                      "The missing part is the whole take away the part we "
                      "know."),
            capture(sl, lambda: number_line(
                sl, 1.15, 5.42, 5.00, ["27", "57", "60", "63"],
                jumps=[(0, 1, "+30"), (1, 2, "+3"), (2, 3, "+3")]))
            + step_at(sl, 6.90, 4.00, 3,
                      "Count on from 27: 3 tens, then 3, then 3. That is 36."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.95, 6.10, 5.40, "%s = 36" % BOX, size=28, h=0.66))
            + step_at(sl, 6.90, 4.85, 4, "Check by adding: 27 + 36 = 63."),
        ]

    return built(
        prs, "Find the Missing Part", "teacher", draw,
        [
            "SAY:",
            "- 27 plus a box equals 63. What is in the box?",
            "- Draw the bar. 63 is the whole. 27 is one part. The box is the",
            "  other part.",
            "- A missing part means whole take away part: 63 take away 27.",
            "- I count on from 27. Add 3 tens to get 57. Add 3 to get 60.",
            "  Add 3 more to get 63. 30 and 3 and 3 is 36.",
            "- Check: 27 and 36 is 63.",
            "",
            "DO:",
            "- Model the jumps on a blank number line on the board as well.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Where is the box? After the plus. What do I know? 27, and the whole, 63.",
            "- Is the box a part or the whole? A part. What undoes adding? Taking away.",
            "- Check it: 27 + 36 = 63. Yes.",
            "",
            "CLICK 1 - the bar.",
            "CLICK 2 - the subtraction that finds the box.",
            "CLICK 3 - counting on along the number line.",
            "CLICK 4 - the answer and the check.",
            "",
            "TEACHER NOTES:",
            "Counting on is the mental strategy from VC2M3A02. Students can also",
            "subtract 27 straight from 63; both are fine if they check.",
        ],
        prompt="27 + %s = 63. What number is in the box?" % BOX,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "72 + 45"), ("B", "72 - 45"), ("C", "45 - 72"),
               ("D", "45 - 27")]

    def draw(sl):
        centres = AL.option_row(sl, options, y=2.20, h=1.00, size=30)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[1][0], centres[1][1], 2.90,
                                         1.20)]
                    + V.answer_banner(sl, 0.80, 3.42, 5.55, "B - 72 - 45 = 27",
                                      size=24, h=0.64)),
            capture(sl, lambda: AL.ppw_shapes(AL.ppw_bar(
                sl, 6.70, 3.38, 5.60, 72, 45, 27, h=0.44, size=19,
                b_label="the missing part"))),
        ]

    return hinge(
        prs, "45 + %s = 72. Which finds the box?" % BOX,
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Copying the + sign",
        "Students who choose A see the + sign and add. But the + tells us how "
        "the parts joined to make 72. The whole is 72, so to find a missing "
        "part we take away the part we know: 72 - 45.",
        [
            "SAY:",
            "- 45 plus a box equals 72. Which number sentence finds the box?",
            "- Think: is the box a part or the whole?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the bar: 72 is the whole, the box is a part.",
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
        AL.ppw_bar(sl, 0.95, 2.40, 5.00, 15, 8, 7, h=0.62, size=26)
        AL.fact_lines(sl, 6.70, 2.30, 5.50,
                      ["8 + 7 = 15", "7 + 8 = 15", "15 - 7 = 8", "15 - 8 = 7"],
                      size=26)
        textbox(sl, 0.95, 4.55, 11.40, 1.80,
                ["9 + %s = 14?  Start with the whole: 14 - 9." % BOX,
                 "14 - 9 = 5, so the box is 5.",
                 "Use cubes: make 14, snap off 9, count what is left."],
                size=21, color=BLACK, space_after=8)

    return reteach(
        prs, "Facts to 20 Undo Each Other",
        "8 + 7 = 15, so 15 - 7 = 8 and 15 - 8 = 7.",
        draw,
        [
            "SAY:",
            "- 8 and 7 make 15. That is the bar.",
            "- If I take the 7 away from 15, the 8 is left.",
            "- So when a part is missing, start with the whole and take away.",
            "- 9 plus a box is 14. Start at 14, take 9 away. 5 is left.",
            "",
            "DO:",
            "- Make a stick of 15 cubes in two colours: 8 and 7.",
            "- Snap the 7 off and count. Then try 14 with 9 snapped off.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        return [
            capture(sl, lambda: big(sl, 0.95, 2.50, 5.40,
                                    "%s - $375 = $158" % BOX, size=32))
            + step_at(sl, 6.90, 2.45, 1,
                      "Write the number sentence. The start is missing."),
            capture(sl, lambda: AL.ppw_shapes(AL.ppw_bar(
                sl, 0.95, 3.40, 5.40, 533, 375, 158, hide="whole", h=0.56,
                size=22, a_label="spent", b_label="left")))
            + step_at(sl, 6.90, 3.30, 2,
                      "The start is the whole. The parts are spent and left."),
            capture(sl, lambda: big(sl, 0.95, 4.95, 5.40, "$375 + $158 = $533",
                                    size=30, color=GREEN))
            + step_at(sl, 6.90, 4.15, 3, "To find the whole, add the parts."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.95, 6.02, 5.40, "Peter started with $533.", size=24,
                h=0.66))
            + step_at(sl, 6.90, 5.00, 4, "Check: $533 - $375 = $158."),
        ]

    return built(
        prs, "We Do: Peter's Money", "turntalk", draw,
        [
            "SAY:",
            "- Peter had some money. He spent 375 dollars and has 158 dollars",
            "  left. How much did he start with?",
            "- Turn and talk: what is missing - a part or the whole?",
            "- The start is missing, so the box comes first.",
            "- Turn and talk: if the whole is missing, do we add or subtract?",
            "- We add the parts: 375 plus 158 is 533.",
            "",
            "DO:",
            "- Turn and talk before each click. Boards up for the sum.",
            "",
            "CLICK 1 - the number sentence.",
            "CLICK 2 - the bar, with the whole missing.",
            "CLICK 3 - adding the parts.",
            "CLICK 4 - the answer and the check.",
            "",
            "TEACHER NOTES:",
            "The take-away word spent pulls students towards subtracting. The",
            "bar is what shows the whole is missing.",
        ],
        prompt="Peter had some money. He spent $375. He has $158 left. How much "
               "did he start with?",
        prompt_size=19,
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "7"), ("B", "35"), ("C", "45"), ("D", "55")]

    def draw(sl):
        centres = AL.option_row(sl, options, y=2.20, h=1.00, size=34)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[2][0], centres[2][1], 2.90,
                                         1.20)]
                    + V.answer_banner(sl, 0.80, 3.42, 5.55, "C - 45", size=26,
                                      h=0.64)),
            capture(sl, lambda: AL.ppw_shapes(AL.ppw_bar(
                sl, 6.70, 3.38, 5.60, 45, 19, 26, h=0.44, size=19,
                a_label="taken away", b_label="left"))),
        ]

    return hinge(
        prs, "%s - 19 = 26. What is the box?" % BOX,
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Taking away because it says minus",
        "Students who choose A take 19 from 26 because they see a minus sign. "
        "But the box is the start - the whole. 19 was taken away and 26 is "
        "left, so the start is bigger than both: 19 + 26 = 45.",
        [
            "SAY:",
            "- A box take away 19 equals 26. What is in the box?",
            "- Think first: is the box a part or the whole?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the bar: the box is the whole.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, "
            "sideways or down.",
            "COLD CALL: ask a non-volunteer who chose the right letter: "
            "How do you know? Then the class: Do you agree? Add one "
            "thing.",
            "",
            "TEACHER NOTES:",
            "B (35) is a renaming slip: 6 and 9 ones is 15 ones, so 1 ten is",
            "renamed and the tens become 4.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        AL.ppw_bar(sl, 0.95, 2.40, 5.00, 15, 6, 9, hide="whole", h=0.62, size=26,
                   a_label="taken", b_label="left")
        textbox(sl, 6.70, 2.30, 5.60, 2.00,
                ["6 were taken. 9 are left.",
                 "Put them back together: 6 + 9 = 15.",
                 "So the box is 15."],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 4.70, 11.40,
                        "Check: 15 - 6 = 9. It works.", size=24, h=0.66)

    return reteach(
        prs, "When the Start is Missing, Add",
        "%s - 6 = 9. The box is the whole." % BOX,
        draw,
        [
            "SAY:",
            "- A box take away 6 equals 9. The box is where we started.",
            "- 6 were taken away. 9 are left.",
            "- Put them back together and you get the start: 15.",
            "",
            "DO:",
            "- Use 15 cubes. Hide them under a cup, take 6 out, show the 9 left.",
            "- Try next: a box take away 5 equals 8. The box is 13.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_mild(sl, x, y, w, h):
    AL.ppw_bar(sl, x + 0.10, y + 0.02, w - 0.20, 15, 8, 7, h=0.34, gap=0.05,
               size=16)
    textbox(sl, x, y + 0.80, w, 0.32, "15 - 7 = 8      15 - 8 = 7", size=16,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


def _ex_part(sl, x, y, w, h):
    AL.ppw_bar(sl, x + 0.10, y + 0.02, w - 0.20, 63, 27, 36, hide="b", h=0.34,
               gap=0.05, size=16)
    textbox(sl, x, y + 0.80, w, 0.32, "27 + %s = 63:  63 - 27 = 36" % BOX,
            size=16, bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


def _ex_whole(sl, x, y, w, h):
    AL.ppw_bar(sl, x + 0.10, y + 0.02, w - 0.20, 65, 25, 40, hide="whole",
               h=0.34, gap=0.05, size=16)
    textbox(sl, x, y + 0.80, w, 0.32, "%s - 25 = 40:  25 + 40 = 65" % BOX,
            size=16, bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


YOU_DO_PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, find the whole.", "Next, take one part away.",
               "Then, write the part that is left."],
     "worked": _ex_mild, "q_size": 16,
     "questions": [("9 + 6 = 15, so 15 - 6 = %s" % BOX, "%s = 9" % BOX),
                   ("7 + 5 = 12, so 12 - 5 = %s" % BOX, "%s = 7" % BOX),
                   ("8 + %s = 17" % BOX, "%s = 9, because 17 - 8 = 9" % BOX)]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, draw the bar.", "Next, whole take away part.",
               "Then, check by adding."],
     "worked": _ex_part,
     "questions": [("35 + %s = 52" % BOX, "%s = 17" % BOX),
                   ("%s + 48 = 91" % BOX, "%s = 43" % BOX),
                   ("126 + %s = 200" % BOX, "%s = 74" % BOX)]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, draw the bar.", "Next, add the two parts.",
               "Then, check by taking away."],
     "worked": _ex_whole,
     "questions": [("%s - 24 = 38" % BOX, "%s = 62" % BOX),
                   ("%s - 56 = 27" % BOX, "%s = 83" % BOX),
                   ("%s - 145 = 230" % BOX, "%s = 375" % BOX)]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Find the Missing Number", YOU_DO_PARTS,
        top_line="Work in your grid book. Start with Part 1. Choose your model: bar, number line or cubes.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Each part has its own example. Copy the bar, then the facts.",
            "- Part 2: the box is a part, so take away. Part 3: the box is the",
            "  whole, so add.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides.",
            "- Cubes on the tables for anyone who needs to build it.",
            "- Print the Enabling Scaffold for anyone who needs the bars drawn.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same",
            "order. Reveal each answer when most of the room has it.",
            "Part 1: (a) 9  (b) 7  (c) 9.",
            "Part 2: (d) 17  (e) 43  (f) 74.",
            "Part 3: (g) 62  (h) 83  (i) 375.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- Part 3 answers smaller than the numbers in the question. Those",
            "  students subtracted - ask them to draw the bar.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    rows = AL.array(sl, x + 0.10, y + 0.10, 4, 6, dot=0.24, gap=0.08)
    textbox(sl, x + 0.10, y + 1.38, 1.90, 0.32, "4 rows of 6", size=14,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    AL.fact_lines(sl, x + 2.35, y + 0.02, 2.80,
                  ["4 × 6 = 24", "6 × 4 = 24", "24 ÷ 4 = 6",
                   "24 ÷ 6 = 4"], size=19, gap=0.36)
    textbox(sl, x, y + 1.82, w, 0.40,
            "%s ÷ 4 = 6?  Think 4 × 6 = 24, so %s = 24." % (BOX, BOX),
            size=16, bold=True, color=GREEN)
    textbox(sl, x, y + 2.26, w, 0.40, "Multiplication undoes division.",
            size=16, bold=True, color=CHALK)
    return rows


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, draw an array.",
         "Next, write two × facts and two ÷ facts.",
         "Then, use × to undo ÷."],
        _ex_extension,
        [
            ("Write the fact family for 5 × 7 = 35.",
             "7 × 5 = 35,  35 ÷ 5 = 7,  35 ÷ 7 = 5"),
            ("240 ÷ 20 = %s.  Think: 20 × %s = 240." % (BOX, BOX),
             "%s = 12, because 20 × 12 = 240" % BOX),
            ("A baker packs 48 muffins in boxes of 6. She sells 5 boxes. How "
             "many boxes are left?",
             "48 ÷ 6 = 8 boxes.  8 - 5 = 3 boxes left."),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- This is the same idea with times and divide. Multiplication and",
            "  division undo each other too.",
            "- Use the array in the example. One array gives four facts.",
            "",
            "DO:",
            "- Print the Extension sheet for anyone who wants more room.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 7 x 5 = 35, 35 divided by 5 = 7, 35 divided",
            "by 7 = 5. (k) 12. (l) 8 boxes packed, 3 left.",
            "This is the Level 5 descriptor VC2M5A01 - families of number facts.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (l), students who stop at 8. Ask them to read the last",
            "  sentence again - there are two steps.",
        ],
        blurb="Level 5: times and divide",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Algebra: Addition and Subtraction Undo Each Other",
    header_notes=[
        "SAY:",
        "- This week is all about finding missing numbers.",
        "- Today: adding and subtracting undo each other.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 1 of 4. This is the foundation for the week -",
        "Session 2 uses it on both sides of an equals sign, Session 3 repeats",
        "it with multiplication and division.",
        "Have connecting cubes on the front bench and a tub per table.",
        "",
        "PRIOR KNOWLEDGE: addition and subtraction facts to 20, and counting on by",
        "tens. If facts to 20 are shaky, use cubes and the re-teach slides.",
    ],
    review_focus="Partition Numbers into Thousands, Hundreds, Tens and Ones",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value from last week.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the Week 2 place value unit. Keep it brisk -",
        "this is recall, not new teaching.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Undo It",
    launch_materials="Connecting cubes, about 30 per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes. I need the cubes.",
        "",
        "DO:",
        "- Make a stick of 24 cubes before the lesson: 16 of one colour and 8",
        "  of another.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 1)),
    intention="We are learning to use addition and subtraction to undo each "
              "other and find missing numbers.",
    criteria=["I can write the facts that go with a bar, like 15 - 7 = 8.",
              "I can find a missing number, like 27 + %s = 63." % BOX,
              "I can check my answer with the inverse."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion uses facts to 20, so it is in reach for everyone.",
        "The second is today's new move. The third is the habit we want all",
        "week: every answer gets checked with the inverse.",
    ],
    word_a="Inverse",
    word_b="Unknown value",
    mini_a=mini_inverse,
    mini_b=mini_unknown,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_inverse,
    vocab_b=vocab_unknown,
    explore_title="Addition and Subtraction Undo Each Other",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Practice sheet has the same questions as the first Your Turn",
        "  slide, with the bars drawn and room to work. Print it only if your",
        "  class needs paper. Click the link to open it.",
        "- Print the Enabling Scaffold before the lesson for students who need",
        "  the bars already drawn.",
        "- Keep cubes on the tables.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show your check.",
    exit_questions=("46 + %s = 81" % BOX,
                    "Sam says %s - 28 = 45, so %s = 17. Find his mistake and fix "
                    "it." % (BOX, BOX)),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two missing numbers. Show the check for each one.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 35, because 81 - 46 = 35. Sam took 28 away from 45, but the",
        "box is the whole, so add: 45 + 28 = 73.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Sam still",
        "  subtract for a missing whole; re-teach it before Session 2.",
    ],
    reflect_criteria=["I can write the facts that go with a bar.",
                      "I can find a missing number with the inverse.",
                      "I can check my answer with the inverse."],
    reflect_question="Turn and talk: how do you know whether to add or take "
                     "away to find the box?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how you know whether to add or take",
        "  away to find the box.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: if the box is a part, take away; if it is the whole, add.",
        "Tomorrow the box moves to the other side of the equals sign.",
    ],
)
