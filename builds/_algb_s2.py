"""
Session 2 - Multiplication and Division Undo Each Other (Year 3/4, Term 4 Week 3).

Core: VC2M3A03 - multiplication facts for 3, 4, 5 and 10 and their related
division facts; VC2M4A02 - facts to 10 x 10 and related division facts, and
the patterns in them (arrays).

Floor: VC2M2A03 - twos facts and their division facts by doubling and halving;
VC2M2A04 - multiplication as repeated addition, division as sharing. Every Mild
item and both re-teach slides sit there.

Ceiling: VC2M5A01 - families of facts and the inverse used to make division
easier (240 / 20 by thinking 20 x box = 240); multiplication is commutative but
division is not (VC2M5A02 elaboration). Extension only.

Daily Review (as briefed): place value - expanded (factor) form. Fluency (as
briefed): sequences of multiples of 3 and 4.

Idea banks: VCAA Level 3 Multiplicative thinking Lesson 9 (fact family from a
3 x 4 array; every division starts with the total; the 4 / 12 direction error)
and Lesson 1 (x4 as double double).
"""

from pptx.dml.color import RGBColor
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, \
    add_shape, capture, textbox
import _pv_vis as PV
import _algb_vis as AL
import _algb_kit as K
from _algb_common import hinge, reteach, review_slide, vocab_card, \
    you_do_extension, you_do_parts

BOX = K.BOX
DIV = "÷"
TIMES = "×"
HTO = ["H", "T", "O"]
THTO = ["Th", "H", "T", "O"]


def t(text):
    """Write x and / in source; print the real signs on the slide."""
    return text.replace(" x ", " %s " % TIMES).replace(" / ", " %s " % DIV)


def cover(sl, slot, text, size=22, fill=BLUE):
    x, y, w, h = slot
    box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.color.rgb = WHITE
    box.line.width = Pt(1.5)
    return [box, textbox(sl, x, y, w, h, str(text), size=size, bold=True,
                         color=WHITE, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE, wrap=False)]


# ======================================================================================
# Daily Review - place value: expanded (factor) form
# ======================================================================================

def _chart_352(sl, x, y, w, h):
    PV.pv_chart(sl, x + 0.10, y, HTO, rows=1, values=[["3", "5", "2"]],
                col_w=0.85, head_h=0.38, row_h=0.56, size=24, head_size=15)


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Expanded (Factor) Form",
        t("Factor form shows each digit x its place: 352 = 3 x 100 + 5 x 10 + 2 x 1."),
        [
            {"q": "Write 352 in factor form.",
             "a": t("3 x 100 + 5 x 10 + 2 x 1"), "draw": _chart_352},
            {"q": t("6 x 1000 + 4 x 100 + 9 x 10 + 2 x 1 = ?"), "a": "6492"},
            {"q": t("5 x 1000 + 7 x 10 + 3 x 1 = ?"), "a": "5073 (no hundreds)"},
            {"q": "Write 8041 in factor form.",
             "a": t("8 x 1000 + 4 x 10 + 1 x 1")},
        ],
        [
            "SAY:",
            "- Daily Review. Factor form: each digit times the value of its place.",
            "- Read the example with me. 3 times 100, 5 times 10, 2 times 1.",
            "- Number 3 and number 4 have a zero. Watch for the missing place.",
            "",
            "DO:",
            "- About 30 seconds each. Write it... Chin it... Show me. Then click.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval from the Week 2 place value unit. Factor form uses",
            "multiplication, which leads straight into today's lesson.",
            "",
            "WATCH FOR:",
            "- Number 3 written as 573. The zero is needed to hold the hundreds",
            "  place: 5073.",
        ],
        prompt_size=17,
        question_size=19,
        answer_size=22,
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 3 and 4
# ======================================================================================

FLUENCY_FOCUS = "Multiples of 3 and 4"

FLUENCY_MODEL = dict(
    title="I Do: Multiples of 4 Past 40",
    icon_name="teacher",
    prompt="Start at 24. Add 4 every time. Watch the ones digit.",
    items=[24, 28, 32, 36, 40, 44, 48, 52, 56, 60],
    step_text="+4",
    steps=[
        {"show": [2], "flag": 2,
         "text": "28 + 4: 8 ones and 4 ones is 12 ones. Rename 10 ones as 1 ten."},
        {"show": [3, 4], "flag": 4,
         "text": "36, then 40. 6 ones and 4 ones is 10 ones - 1 ten, 0 ones."},
        {"show": [5, 6, 7], "flag": 7,
         "text": "44, 48, then 52. 8 + 4 is 12 ones, so we rename again."},
        {"show": [8, 9], "flag": 9,
         "text": "56, then 60. 6 + 4 is 10 ones - rename as 1 ten: 60."},
    ],
    rule="Pattern rule: add 4. The ones digits go 4, 8, 2, 6, 0 again and again.",
    note_lines=[
        "SAY:",
        "- Multiples of 4, starting at 24. Add 4 each time.",
        "- 28 add 4. 8 ones and 4 ones is 12 ones.",
        "- 10 of those ones become 1 ten, so we write 32.",
        "- Look at the ones digits when we finish. They repeat.",
        "",
        "DO:",
        "- Choral count back from 60 to 24 when it is all on screen.",
        "",
        "CLICK 1 - 32, with the rename flagged.",
        "CLICK 2 - 36 and 40, with the rename flagged.",
        "CLICK 3 - 44, 48 and 52, with the rename flagged.",
        "CLICK 4 - 56 and 60, with the rename flagged.",
        "CLICK 5 - the pattern rule.",
        "",
        "TEACHER NOTES:",
        "A 4s fact is a 2s fact doubled: 4 x 7 is double 14, which is 28.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 3 Past 30",
    icon_name="whiteboard",
    prompt="Write the missing multiples of 3 on your whiteboard.",
    items=[30, 33, None, 39, None, 45, None, 51, None, 57],
    step_text="+3",
    steps=[
        {"fill": [(2, "36")], "text": "33 + 3 = 36. No rename - 6 ones fit."},
        {"fill": [(4, "42")], "flag": 4,
         "text": "39 + 3 is 12 ones. Rename 10 ones as 1 ten: 42."},
        {"fill": [(6, "48")], "flag": 7,
         "text": "45 + 3 = 48. Then 48 + 3 is 11 ones - rename: 51."},
        {"fill": [(8, "54")], "text": "51 + 3 = 54. Then 54 + 3 = 57."},
    ],
    rule="Pattern rule: add 3. The numbers go even, odd, even, odd.",
    note_lines=[
        "SAY:",
        "- Your turn. Multiples of 3 from 30. Write the four missing numbers.",
        "- One of them needs a rename. Find it.",
        "- Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 90 seconds. Scan the boards before each click.",
        "",
        "CLICK 1 - 36.",
        "CLICK 2 - 42, with the rename flagged.",
        "CLICK 3 - 48, and the rename into 51 flagged.",
        "CLICK 4 - 54.",
        "CLICK 5 - the pattern rule.",
        "",
        "WATCH FOR:",
        "- 312 written for 39 + 3. That is 3 tens and 12 ones side by side -",
        "  rename 10 ones as 1 more ten: 42.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 3 and 4",
    worked=dict(
        items=[64, 68, None, 76, None, 84],
        step_text="+4",
        answers={2: "72", 4: "80"},
        caption="Rule: add 4",
        hints=[
            "First, find the jump between two numbers.",
            "Next, add the same jump each time.",
            "Then, rename when the ones go past 9.",
            "Going down? The rule is take away.",
        ],
    ),
    questions=[
        ("16, 20, 24, __, __", "28, 32"),
        ("27, 30, 33, __, __", "36, 39"),
        ("36, 40, __, 48, __", "44, 52"),
        ("42, __, 48, __, 54", "45, 51"),
        ("60, 56, 52, __, __", "48, 44"),
        ("51, 48, __, __, 39", "45, 42"),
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
        "Number 4 has gaps in two places. Find the jump from 48 to 54 first:",
        "two jumps of 3.",
    ],
)


# ======================================================================================
# Launch - equal groups made, then shared back (Level 2: repetition)
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: K.groups(sl, 1.10, 2.25, 3, 4)),
            capture(sl, lambda: K.equation(sl, 7.20, 2.30,
                                           ["4", "+", "4", "+", "4", "=", "12"],
                                           size=30)),
            capture(sl, lambda: K.equation(sl, 7.20, 3.15, ["3", TIMES, "4", "=",
                                                            "12"], size=34)),
            capture(sl, lambda: [
                textbox(sl, 1.10, 3.75, 5.50, 0.50,
                        "Now share 12 counters back into 3 groups.", size=19,
                        bold=True, color=CHALK),
                K.equation(sl, 7.20, 4.20, ["12", DIV, "3", "=", "4"], size=34)]),
            capture(sl, lambda: PV.rule_banner(
                sl, 1.10, 5.55, 11.20,
                "Sharing undoes making groups. We are back to 4 in each group.",
                size=21, h=0.72)),
        ]

    return K.reveal_slide(
        prs, "Making Groups and Sharing Them", "materials", draw,
        [
            "SAY:",
            "- Here are 3 groups with 4 counters in each.",
            "- 4 and 4 and 4 is 12. That is 3 groups of 4: 3 times 4 is 12.",
            "- Now I share the 12 counters back into 3 groups.",
            "- How many in each group? 4. Sharing undid making the groups.",
        ],
        ["the 3 groups of 4.",
         "4 + 4 + 4 = 12, repeated addition.",
         "3 x 4 = 12.",
         "12 shared into 3 groups: 12 / 3 = 4.",
         "the big idea: sharing undoes making groups."],
        [
            "DO:",
            "- Make the groups with real counters, then share them back out.",
            "",
            "TEACHER NOTES:",
            "Level 2 floor: multiplication as repeated addition, division as",
            "sharing. Some of you may remember this; if it feels new, that is okay.",
        ],
        prompt="Watch the counters. Do we end up where we started?",
    )


# ======================================================================================
# Vocabulary - array, division
# ======================================================================================

def mini_array(sl, cx, top, cw, ch):
    w = AL.array_w(4, dot=0.36, gap=0.14)
    AL.array(sl, cx - w / 2.0, top + 0.35, 3, 4, dot=0.36, gap=0.14)
    textbox(sl, cx - 2.00, top + 1.90, 4.00, 0.50, "3 rows of 4", size=20,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_division(sl, cx, top, cw, ch):
    K.groups(sl, cx - 1.95, top + 0.35, 3, 4, ring_w=1.15, ring_h=1.05, gap=0.25,
             dot=0.22)
    textbox(sl, cx - 2.00, top + 1.80, 4.00, 0.50, t("12 / 3 = 4"), size=22,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Array. Things set out in equal rows.",
    "- Division. Sharing or grouping a total into equal parts.",
    "",
    "DO:",
    "- Everyone, together, on three: array. Then: division.",
    "",
    "TEACHER NOTES:",
    "Yesterday's word, inverse, comes back today: division is the inverse of",
    "multiplication.",
]


def vocab_array(prs):
    def example(sl, x, y, w, h):
        aw = AL.array_w(6, dot=0.34, gap=0.14)
        AL.array(sl, x + (w - aw) / 2.0, y + 0.25, 3, 6, dot=0.34, gap=0.14)
        textbox(sl, x + 0.20, y + 1.85, 4.90, 0.50, t("3 rows of 6.  3 x 6 = 18"),
                size=19, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        PV.scatter(sl, x + 1.00, y + 0.15, 3.30, 1.45, 18, dot=0.22)
        textbox(sl, x + 0.20, y + 1.85, 4.90, 0.50, "Not in equal rows.",
                size=19, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Array",
        "An array is a set of objects arranged in equal rows and equal columns.",
        ["Every row has 6. There are 3 rows.", t("So 3 x 6 = 18.")],
        ["18 counters in a heap.", "You cannot read a times fact from it."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An array has equal rows. Count the rows with me: 1, 2, 3.",
            "- How many in each row? 6. So 3 rows of 6 is 18.",
            "- The non-example is 18 counters too. Can you read a fact from it?",
            "- No - the rows are not equal.",
            "",
            "DO:",
            "- Turn and tell: what makes it an array? Voices off on the clap.",
            "",
            "TEACHER NOTES:",
            "Arrays let you see two times facts and two division facts at once.",
        ],
    )


def vocab_division(prs):
    def example(sl, x, y, w, h):
        K.groups(sl, x + 0.35, y + 0.20, 3, 4, ring_w=1.35, ring_h=1.20, gap=0.30,
                 dot=0.24)
        textbox(sl, x + 0.20, y + 1.70, 4.90, 0.50, t("12 / 3 = 4"), size=22,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        K.groups(sl, x + 0.35, y + 0.20, 3, 4, ring_w=1.35, ring_h=1.20, gap=0.30,
                 dot=0.24, sizes=[6, 4, 2])
        textbox(sl, x + 0.20, y + 1.70, 4.90, 0.50, "Groups not equal.", size=20,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Division",
        "Division is sharing or grouping a total into equal parts. It undoes "
        "multiplication.",
        ["12 shared into 3 equal groups.", "4 in each group."],
        ["12 split into 6, 4 and 2.", "Not equal, so it is not division."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Division means sharing a total into equal groups.",
            "- 12 shared into 3 groups. 4 in each. 12 divided by 3 is 4.",
            "- The non-example still has 12. Is each group the same? No.",
            "",
            "DO:",
            "- Everyone, together, on three: equal groups.",
            "",
            "TEACHER NOTES:",
            "Every division starts with the total. That is the rule the first",
            "hinge question checks.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

FACTS_12 = [t("3 x 4 = 12"), t("4 x 3 = 12"), t("12 / 3 = 4"), t("12 / 4 = 3")]
ARR_X, ARR_Y, DOT, GAP = 2.20, 2.55, 0.42, 0.18


def i_do_1(prs):
    def base(sl):
        AL.array(sl, ARR_X, ARR_Y, 3, 4, dot=DOT, gap=GAP)

    def fact(index):
        return lambda sl: textbox(sl, 1.60, 4.55 + index * 0.56, 4.60, 0.52,
                                  FACTS_12[index], size=28, bold=True,
                                  color=BLACK if index < 2 else BLUE)

    def rows(sl):
        textbox(sl, 0.75, ARR_Y + 0.55, 1.35, 0.50, "3 rows", size=19, bold=True,
                color=ORANGE, align=PP_ALIGN.RIGHT)
        fact(0)(sl)

    def cols(sl):
        textbox(sl, ARR_X - 0.20, 2.05, 2.80, 0.40, "4 columns", size=19,
                bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
        fact(1)(sl)

    return K.step_slide(
        prs, "I Do: One Array, Four Facts", "teacher", base,
        [
            {"text": t("3 rows of 4: 3 x 4 = 12."), "label": "3 rows of 4.",
             "draw": rows},
            {"text": t("Turn it: 4 columns of 3. 4 x 3 = 12."),
             "label": "4 columns of 3.", "draw": cols},
            {"text": t("Start at the total: 12 / 3 = 4."),
             "label": "the first division fact.", "draw": fact(2)},
            {"text": t("Share into 4 columns: 12 / 4 = 3."),
             "label": "the second division fact.", "draw": fact(3)},
        ],
        [
            "SAY:",
            "- Here is an array. 3 rows, 4 in each row. 3 times 4 is 12.",
            "- Look at it the other way. 4 columns of 3. 4 times 3 is 12 too.",
            "- Now I undo it. I start at the total, 12.",
            "- 12 shared into 3 rows is 4. 12 shared into 4 columns is 3.",
        ],
        [
            "DO:",
            "- Build the array with counters on the visualiser as you speak.",
            "",
            "TEACHER NOTES:",
            "Same shape as yesterday's bar: 3 numbers, 4 facts. The total starts",
            "every division, just as the whole started every take-away.",
        ],
        prompt="One array, three numbers. How many facts?",
        final=("3 numbers make 4 facts.", 24),
        final_label="the rule for the family.",
    )


def i_do_2(prs):
    slots = {}

    def base(sl):
        eq = K.equation(sl, 0.95, 2.05, ["4", TIMES, None, "=", "28"], size=36,
                        box_w=1.15, h=0.90, centre_w=5.60)
        slots["box"] = eq["slots"][0]

    def bar(sl):
        slots["bar"] = K.equal_bar(sl, 0.95, 3.15, 5.50, 28, 4)["slots"]

    def undo(sl):
        eq = K.equation(sl, 0.95, 4.40, ["28", DIV, "4", "=", None], size=28,
                        box_w=0.90, h=0.66, centre_w=5.60)
        slots["undo"] = eq["slots"][0]

    def count(sl):
        textbox(sl, 0.95, 5.25, 5.50, 0.50, "4, 8, 12, 16, 20, 24, 28", size=22,
                bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.75, 5.50, 0.46, "That is 7 fours.", size=20, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    def answer(sl):
        for slot in slots["bar"]:
            cover(sl, slot, "7")
        K.fill(sl, slots["box"], "7", size=32)
        K.fill(sl, slots["undo"], "7", size=26)

    return K.step_slide(
        prs, "I Do: Undo the Times", "teacher", base,
        [
            {"text": "28 is the total, in 4 equal parts. The box is one part.",
             "label": "the bar - 28 in 4 equal parts.", "draw": bar},
            {"text": t("Undo x 4 with / 4: 28 / 4 = ?"),
             "label": "the division that undoes it.", "draw": undo},
            {"text": "Count in 4s to 28. How many fours?",
             "label": "counting in fours to 28.", "draw": count},
            {"text": t("7 fours make 28. So 4 x 7 = 28 and the box is 7."),
             "label": "7 in every part and in the box.", "draw": answer},
        ],
        [
            "SAY:",
            "- 4 times something is 28. The box is the size of each group.",
            "- 28 is the total, shared into 4 equal parts.",
            "- To undo times 4, I divide by 4. 28 divided by 4.",
            "- I count in fours: 4, 8, 12, 16, 20, 24, 28. That is 7 fours.",
            "- So the box is 7. Check: 4 times 7 is 28.",
        ],
        [
            "DO:",
            "- Keep fingers up as you count in fours, so students see the 7.",
            "",
            "TEACHER NOTES:",
            "VC2M3A03: use a times fact to find the related division fact.",
        ],
        prompt=t("4 x " + BOX + " = 28. Undo the times."),
        final=(t("Check: 4 x 7 = 28"), 24),
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", t("15 / 3 = 5")), ("B", t("3 / 15 = 5")),
               ("C", "15 - 3 = 12"), ("D", t("5 x 15 = 75"))]

    def draw(sl):
        centres = AL.option_row(sl, options, y=2.25, size=24)
        aw = AL.array_w(5, dot=0.30, gap=0.12)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[0][0], centres[0][1], 2.85,
                                         1.20)]
                    + PV.answer_banner(sl, 0.80, 3.48, 5.50,
                                       "A - same three numbers.", size=21, h=0.62)),
            capture(sl, lambda: [
                AL.flat(AL.array(sl, 6.90, 3.50, 3, 5, dot=0.30, gap=0.12)),
                textbox(sl, 6.90 + aw + 0.25, 3.55, 3.30, 1.10,
                        ["15 shared into 3 rows.", "5 in each row."], size=19,
                        bold=True, color=CHALK, space_after=4)]),
        ]

    return hinge(
        prs, "Which fact is in the family?",
        t("5 x 3 = 15. Which fact belongs to the same family? Show A, B, C or D."),
        draw,
        "Starting a division with a part",
        "Students who pick B have the right three numbers but start the division "
        "with a part. They know the family shares its numbers, so the order "
        "looks free. Every division starts with the total that is shared: 15. "
        "3 shared into 15 groups cannot give 5.",
        [
            "SAY:",
            "- 5 times 3 is 15. Which fact is in the same family?",
            "- 10 seconds. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Scan for B before you click.",
            "- Cold call one A: How do you know? I know it is A because ...",
            "",
            "CLICK 1 - the answer, A.",
            "CLICK 2 - the array: 15 shared into 3 rows of 5.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        AL.array(sl, 1.20, 2.40, 2, 6, dot=0.48, gap=0.18)
        textbox(sl, 1.10, 3.75, 4.20, 0.50, "2 rows of 6", size=20, bold=True,
                color=ORANGE, align=PP_ALIGN.CENTER)
        AL.fact_lines(sl, 7.40, 2.25, 5.00,
                      ["Double 6 is 12.", t("2 x 6 = 12"), "Half of 12 is 6.",
                       t("12 / 2 = 6")], size=28, gap=0.62)
        textbox(sl, 0.95, 5.05, 11.60, 1.30,
                ["Doubling makes the total. Halving shares it back.",
                 "A division starts with the total: 12 shared into 2 rows is 6.",
                 t("So it is 12 / 2. Never 2 / 12.")],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "Double It, Then Halve It",
        "Halving undoes doubling. Start with the total.",
        draw,
        [
            "SAY:",
            "- 2 rows of 6. Double 6 is 12. 2 times 6 is 12.",
            "- Now halve it. Half of 12 is 6. 12 divided by 2 is 6.",
            "- The halving starts with the total, 12.",
            "",
            "DO:",
            "- Make 2 rows of 6 counters. Split them into the two rows.",
            "- Then try double 8 and half of 16 together on whiteboards.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    slots = {}

    def base(sl):
        textbox(sl, 0.95, 2.02, 5.70, 0.80,
                ["24 apples go into bags of 6.", "How many bags?"],
                size=20, bold=True, color=BLACK, space_after=4)

    def sentence(sl):
        eq = K.equation(sl, 0.95, 2.85, ["6", TIMES, None, "=", "24"], size=32,
                        box_w=1.10, h=0.82, centre_w=5.60)
        slots["box"] = eq["slots"][0]

    def rows(sl):
        AL.array(sl, 1.30, 3.90, 4, 6, dot=0.30, gap=0.12)
        AL.fact_lines(sl, 4.05, 3.82, 2.40, ["6", "12", "18", "24"], size=18,
                      color=ORANGE, gap=0.42)

    def undo(sl):
        textbox(sl, 0.95, 5.75, 5.60, 0.50, t("24 / 6 = 4"), size=26,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def answer(sl):
        K.fill(sl, slots["box"], "4", size=30)

    return K.step_slide(
        prs, "We Do: Bags of Apples", "turntalk", base,
        [
            {"text": "Write a number sentence. The bags are the box.",
             "label": "6 x box = 24.", "draw": sentence},
            {"text": "Make rows of 6 until we reach 24.",
             "label": "the array, counted in sixes.", "draw": rows},
            {"text": "Undo the times: how many sixes in 24?",
             "label": "24 / 6 = 4.", "draw": undo},
            {"text": "Write 4 in the box.", "label": "4 in the box.",
             "draw": answer},
        ],
        [
            "SAY:",
            "- 24 apples, 6 in each bag. We do not know the bags. That is the box.",
            "- ASK: What number sentence matches? 15 seconds, then turn and tell.",
            "  I think it is ... because ...",
            "- Let's build rows of 6 and count: 6, 12, 18, 24.",
            "- ASK: How many rows? Fingers, voices off. EXPECT: 4.",
            "- 24 divided by 6 is 4. So there are 4 bags.",
        ],
        [
            "DO:",
            "- Cold call one student: How do you know it is 4? Bounce: do you",
            "  agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "6s facts are Level 4 (VC2M4A02). A quick way: double the 3s fact.",
            "3 x 4 = 12, so 6 x 4 = 24.",
        ],
        prompt="Turn and talk at each step.",
        final=(t("Check: 6 x 4 = 24. There are 4 bags."), 20),
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "40"), ("B", "13"), ("C", "3"), ("D", "45")]

    def draw(sl):
        textbox(sl, 0.95, 1.62, 11.20, 0.70, t(BOX + " / 5 = 8"), size=34,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        centres = AL.option_row(sl, options, y=2.62, h=0.90, size=30)
        aw = AL.array_w(8, dot=0.24, gap=0.09)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[0][0], centres[0][1], 2.85,
                                         1.10)]
                    + PV.answer_banner(sl, 0.80, 3.80, 5.50, "A - 40", size=24,
                                       h=0.62)
                    + [textbox(sl, 0.80, 4.55, 5.50, 0.46, t("8 x 5 = 40"),
                               size=24, bold=True, color=GREEN,
                               align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: [
                AL.flat(AL.array(sl, 6.90, 3.75, 5, 8, dot=0.24, gap=0.09)),
                textbox(sl, 6.90 + aw + 0.20, 3.80, 2.90, 1.20,
                        ["5 rows of 8.", "40 in all."], size=19, bold=True,
                        color=CHALK, space_after=4)]),
        ]

    return hinge(
        prs, "What goes in the box?", None, draw,
        "The box is the total, not a part",
        "Students who pick C think division always makes a smaller number, so "
        "they take 5 from 8. Here the box is the total that was shared into 5 "
        "groups of 8. Undo divide by 5 with times 5: 8 × 5 = 40.",
        [
            "SAY:",
            "- Something divided by 5 is 8. What goes in the box?",
            "- 15 seconds. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Scan for C. Cold call one A: How do you know?",
            "",
            "CLICK 1 - the answer, A, and 8 x 5 = 40.",
            "CLICK 2 - the array: 5 rows of 8 is 40.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        K.equation(sl, 0.95, 2.10, [None, DIV, "2", "=", "6"], size=36,
                   box_w=1.10, h=0.90, centre_w=5.60)
        K.groups(sl, 1.30, 3.30, 2, 6, ring_w=2.10, ring_h=1.30, gap=0.50)
        textbox(sl, 7.20, 2.30, 5.20, 1.70,
                ["2 groups of 6.", "6 + 6 = 12", "Double 6 is 12."],
                size=26, bold=True, color=GREEN, space_after=8)
        textbox(sl, 0.95, 5.10, 11.60, 1.30,
                ["The box is the total that was shared into 2 groups.",
                 "Each group has 6. Put the groups back together: 6 + 6 = 12.",
                 t("So " + BOX + " = 12. Check: 12 / 2 = 6.")],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "Put the Groups Back Together",
        "The box is the total. Add the equal groups back up.",
        draw,
        [
            "SAY:",
            "- Something shared into 2 groups gives 6 in each.",
            "- Put the 2 groups back together. 6 and 6 is 12.",
            "- So the box is 12. Double 6 is 12.",
            "",
            "DO:",
            "- Use two paper plates and 12 counters. Then try box / 2 = 9.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_p1(sl, x, y, w, h):
    AL.array(sl, x + 0.10, y + 0.12, 2, 5, dot=0.22, gap=0.08)
    AL.fact_lines(sl, x + 1.70, y + 0.02, 1.90,
                  [t("2 x 5 = 10"), t("10 / 2 = 5"), t("10 / 5 = 2")], size=14,
                  gap=0.33)


def _worked_p2(sl, x, y, w, h):
    AL.array(sl, x + 0.10, y + 0.10, 3, 4, dot=0.20, gap=0.08)
    AL.fact_lines(sl, x + 1.55, y - 0.04, 2.00, FACTS_12, size=12, gap=0.24)


def _worked_p3(sl, x, y, w, h):
    K.equal_bar(sl, x + 0.10, y + 0.06, 1.90, 28, 4, part=7, h=0.32, size=13,
                gap=0.06)
    textbox(sl, x + 2.18, y + 0.04, w - 2.18, 0.90,
            [t("4 x " + BOX + " = 28"), t("28 / 4 = 7")], size=13, bold=True,
            color=GREEN, space_after=6, wrap=False)


PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, read the times fact.", "Next, find the total.",
               "Then, share it back."],
     "worked": _worked_p1, "ex_h": 1.36,
     "questions": [(t("2 x 7 = 14. So 14 / 2 = " + BOX), "7"),
                   ("Double 9 is 18. Half of 18?", "9"),
                   (t(BOX + " / 2 = 8"), "16, because 8 + 8 = 16")]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, count rows and columns.", "Next, write 2 times facts.",
               "Then, write 2 division facts."],
     "worked": _worked_p2, "ex_h": 1.36,
     "questions": [("Array of 4 rows of 5: 4 facts", t("20 / 4 = 5, 20 / 5 = 4")),
                   ("Array of 3 rows of 8: 4 facts", t("24 / 3 = 8, 24 / 8 = 3")),
                   (t("7 x 6 = 42: 4 facts"), t("42 / 7 = 6, 42 / 6 = 7"))]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, find the total.", "Next, undo: divide or times.",
               "Then, check it."],
     "worked": _worked_p3, "ex_h": 1.36,
     "questions": [(t("5 x " + BOX + " = 35"), "7"),
                   (t(BOX + " x 3 = 27"), "9"),
                   (t(BOX + " / 4 = 6"), t("24  (6 x 4)"))]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Undo the Times", PARTS,
        [
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every part has a worked example. Copy how it is set out.",
            "- Part 2: draw the array first, then write the four facts.",
            "- Part 3: the box - is it a group or the total? Then undo.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Counters on the tables.",
            "- Enabling Scaffold for anyone who needs the arrays drawn.",
            "",
            "CLICK 1 to 9 - the answers to (a) to (i), one at a time.",
            "",
            "TEACHER NOTES:",
            "Part 2 answers show the division facts; the times facts are the",
            "rows and columns both ways round (4 x 5 = 20, 5 x 4 = 20 ...).",
            "",
            "WATCH FOR:",
            "- (i) answered as 2 or 10. The box is the total that was shared, so",
            "  times it back: 6 x 4 = 24.",
        ],
        top_line="Work in your grid book. Start with Part 1, then Parts 2 and 3.",
    )


def _worked_ext(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.36, "Divide by thinking times.", size=15, bold=True,
            color=BLACK)
    top = K.equation(sl, x, y + 0.42, ["180", DIV, "30", "=", None], size=24,
                     box_w=0.80, h=0.58)
    low = K.equation(sl, x, y + 1.08, ["30", TIMES, None, "=", "180"], size=24,
                     box_w=0.80, h=0.58)
    K.fill(sl, top["slots"][0], "6", size=24)
    K.fill(sl, low["slots"][0], "6", size=24)
    textbox(sl, x, y + 1.78, w, 0.46, t("3 x 6 = 18, so 30 x 6 = 180."), size=18,
            bold=True, color=ORANGE)
    textbox(sl, x, y + 2.28, w, 0.46, "So 180 " + DIV + " 30 = 6.", size=20,
            bold=True, color=GREEN)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, turn the divide into a times.", "Next, use a fact you know.",
         "Then, check by dividing."],
        _worked_ext,
        [
            (t("240 / 40 = " + BOX + ". Think: 40 x " + BOX + " = 240."),
             t("6, because 4 x 6 = 24, so 40 x 6 = 240.")),
            (t("Ava says 6 / 3 and 3 / 6 are the same, like 2 x 3 and 3 x 2. "
               "Is she right? Explain."),
             t("No. 6 / 3 = 2, but 3 / 6 is only a half.")),
            ("210 stickers go into packs of 30. Then 3 packs are given away. "
             "How many packs are left?",
             t("4 packs  (210 / 30 = 7, then 7 - 3 = 4)")),
        ],
        [
            "SAY:",
            "- The Extension is for when Parts 1 to 3 are done.",
            "- New move: turn a divide into a times, then use a fact you know.",
            "",
            "DO:",
            "- Extension sheet for students who finish these.",
            "",
            "CLICK 1 to 3 - the answers to (j) to (l), one at a time.",
            "",
            "TEACHER NOTES:",
            "Level 5 (VC2M5A01): the inverse used to make division easier. (k) is",
            "the elaboration's point that multiplication is commutative but",
            "division is not. (l) chains the new move into a two-step problem.",
            "",
            "WATCH FOR:",
            "- (l) answered as 7: they stopped after the first step.",
        ],
        blurb="Level 5: divide by thinking times",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Algebra: Multiplication and Division Undo Each Other",
    header_notes=[
        "SAY:",
        "- Yesterday adding and taking away undid each other.",
        "- Today: multiplying and dividing undo each other.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 2 of 4. Counters for every pair, about 40 each.",
        "Decision points today: Hinge 1 (the total starts every division) and",
        "Hinge 2 (the box is the total).",
    ],
    review_focus="Place Value: Expanded (Factor) Form",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value. Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from Week 2. Keep it brisk - recall, not new teaching.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Equal Groups",
    launch_materials="Counters: 12 for the demonstration, about 40 per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes. I need the counters.",
        "",
        "DO:",
        "- Set out 3 groups of 4 counters before the lesson.",
    ],
    launch=launch,
    intention="We are learning to use multiplication and division to undo each "
              "other and find a missing number.",
    criteria=["I can use a double to find a half.",
              "I can write the fact family for an array.",
              "I can undo to find a missing number."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is the Level 2 twos fact (double 6 is 12, half of 12 is 6)",
        "and is reachable for everyone. Criterion 3 is the new move.",
    ],
    word_a="Array",
    word_b="Division",
    mini_a=mini_array,
    mini_b=mini_division,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_array,
    vocab_b=vocab_division,
    explore_title="Multiplication and Division Undo Each Other",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Your Turn slides work straight into the grid book. Print the",
        "  Practice sheet only if your class needs paper today.",
        "- Print the Enabling Scaffold for students who need the arrays drawn.",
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
    exit_questions=(t("6 x " + BOX + " = 42. What is the box?"),
                    "Write the fact family for 4, 9 and 36."),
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
        "Answers: 7 (42 divided by 6). 4 x 9 = 36, 9 x 4 = 36, 36 / 4 = 9,",
        "36 / 9 = 4.",
        "",
        "WATCH FOR:",
        "- A division written as 4 / 36. Note names for the Session 4 hinge",
        "  'How do we undo it?' and check them first there.",
    ],
    reflect_criteria=["I can use a double to find a half.",
                      "I can write the fact family for an array.",
                      "I can undo to find a missing number."],
    reflect_question="Turn and talk: what undoes times? What undoes divide?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner what undoes times, and what undoes divide.",
        "",
        "TEACHER NOTES:",
        "Looking for: divide undoes times, and times undoes divide.",
        "Tomorrow: the equals sign means both sides are the same amount.",
    ],
)

# The Reflect slide repeats the success criteria word for word.
SESSION_2["reflect_criteria"] = SESSION_2["criteria"]
