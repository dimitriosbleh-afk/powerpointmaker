"""
Session 1 - Addition and Subtraction Undo Each Other (Year 3/4, Term 4 Week 3).

Core: VC2M3A01 - addition and subtraction as inverse operations, applied to
partition numbers and find unknown values in number sentences; VC2M3A02 -
extending facts to 20 into efficient mental strategies with larger numbers
(counting on in jumps of tens and ones).

Floor: VC2M2A02 - addition facts to 20 and their related subtraction facts
(8 + 7 = 15, so 15 - 7 = 8). Every Mild item and both re-teach slides sit there.

Ceiling: VC2M5A01 - the inverse idea carried to multiplication and division,
plus undoing a two-step chain in reverse order (Extension only).

Daily Review (as briefed): place value - partition into thousands, hundreds,
tens and ones and beyond. Fluency (as briefed): sequences of multiples of 3, 4.

Idea banks: VCAA Level 3 Additive strategies Lesson 5 (count forward on an empty
number line to find the difference) and Level 3 Multiplicative thinking Lessons
1-2 (x3 as double and one more group, x4 as double double).
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
import _pv_vis as PV
import _algb_vis as AL
import _algb_kit as K
from _algb_common import hinge, reteach, review_slide, vocab_card, \
    you_do_extension, you_do_parts

THTO = ["Th", "H", "T", "O"]
BOX = K.BOX


# ======================================================================================
# Daily Review - place value: partition into Th, H, T, O and beyond
# ======================================================================================

def _chart_4736(sl, x, y, w, h):
    PV.pv_chart(sl, x + 0.10, y, THTO, rows=1, values=[["4", "7", "3", "6"]],
                col_w=0.80, head_h=0.38, row_h=0.56, size=24, head_size=15)


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Partitioning Numbers",
        "Write each answer on your whiteboard. Use place value.",
        [
            {"q": "Partition 4736 into Th, H, T and O.",
             "a": "4000 + 700 + 30 + 6", "draw": _chart_4736},
            {"q": "What number is 5000 + 200 + 80 + 1?", "a": "5281"},
            {"q": "What is the 6 worth in 36 512?", "a": "6000 (six thousand)"},
            {"q": "3152 = 31 hundreds and ____ ones", "a": "52 ones"},
        ],
        [
            "SAY:",
            "- Daily Review. Place value - breaking numbers into parts.",
            "- Number 1 has a chart to help you. Say what each digit is worth.",
            "- Number 4 is a renaming question. 3 thousands is 30 hundreds.",
            "",
            "DO:",
            "- About 30 seconds each. Write it... Chin it... Show me. Scan, then",
            "  click.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval from the Week 2 place value unit. Number 3 goes",
            "beyond 10 000: the 6 sits in the thousands place.",
            "",
            "WATCH FOR:",
            "- Number 4 answered as 2. That student has read the ones digit. Ask:",
            "  31 hundreds is 3100 - how many more to make 3152?",
        ],
        question_size=21,
        answer_size=24,
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 3 and 4
# ======================================================================================

FLUENCY_FOCUS = "Multiples of 3 and 4"

FLUENCY_MODEL = dict(
    title="I Do: Counting in Multiples of 3",
    icon_name="teacher",
    prompt="Start at 3. Add 3 every time. Watch the ones digit.",
    items=[3, 6, 9, 12, 15, 18, 21, 24, 27, 30],
    step_text="+3",
    steps=[
        {"show": [1, 2], "text": "Start at 3. Add 3: 6. Add 3 again: 9."},
        {"show": [3], "flag": 3,
         "text": "9 + 3 is 12 ones. Rename 10 ones as 1 ten. We write 12."},
        {"show": [4, 5, 6], "flag": 6,
         "text": "15, 18, then 21. 8 + 3 is 11 ones, so we rename again."},
        {"show": [7, 8, 9], "flag": 9,
         "text": "24, 27, then 30. 7 + 3 is 10 ones - rename as 1 ten: 30."},
    ],
    rule="Pattern rule: add 3. These are the multiples of 3. 3 × 10 = 30.",
    note_lines=[
        "SAY:",
        "- Multiples of 3. Start at 3 and add 3 each time.",
        "- 3, 6, 9. Now 9 add 3. That is 12 ones.",
        "- 10 of those ones become 1 ten. So we write 12: 1 ten and 2 ones.",
        "- Count with me to 30. Listen for the renames.",
        "",
        "DO:",
        "- Choral count the sequence back once it is all on screen.",
        "",
        "CLICK 1 - 6 and 9.",
        "CLICK 2 - 12, with the first rename flagged.",
        "CLICK 3 - 15, 18 and 21, with the second rename flagged.",
        "CLICK 4 - 24, 27 and 30, with the rename flagged.",
        "CLICK 5 - the pattern rule.",
        "",
        "TEACHER NOTES:",
        "A quick way to find a 3s fact: double, then add one more group.",
        "3 x 4 is double 4 (8) and one more 4 (12).",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 4",
    icon_name="whiteboard",
    prompt="Write the missing multiples of 4 on your whiteboard.",
    items=[4, 8, None, 16, None, 24, None, 32, None, 40],
    step_text="+4",
    steps=[
        {"fill": [(2, "12")], "flag": 2,
         "text": "8 + 4 is 12 ones. Rename 10 ones as 1 ten: 12."},
        {"fill": [(4, "20")], "flag": 4,
         "text": "16 + 4: 6 ones and 4 ones is 10 ones - that is 1 ten. 20."},
        {"fill": [(6, "28")], "flag": 7,
         "text": "24 + 4 = 28. Then 28 + 4 is 12 ones - rename: 32."},
        {"fill": [(8, "36")], "flag": 9,
         "text": "32 + 4 = 36. Then 36 + 4 is 10 ones - rename: 40."},
    ],
    rule="Pattern rule: add 4. Multiples of 4 are always even.",
    note_lines=[
        "SAY:",
        "- Your turn. Multiples of 4. Write the four missing numbers.",
        "- Look for the rename when the ones go past 9.",
        "- Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 90 seconds. Scan the boards before each click.",
        "",
        "CLICK 1 - 12, with the rename flagged.",
        "CLICK 2 - 20, with the rename flagged.",
        "CLICK 3 - 28, and the rename into 32 flagged.",
        "CLICK 4 - 36, and the rename into 40 flagged.",
        "CLICK 5 - the pattern rule.",
        "",
        "WATCH FOR:",
        "- 16 + 4 written as 110. That is 1 ten and 10 ones written side by",
        "  side - rename the 10 ones as 1 more ten: 20.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 3 and 4",
    worked=dict(
        items=[36, 39, None, 45, None, 51],
        step_text="+3",
        answers={2: "42", 4: "48"},
        caption="Rule: add 3",
        hints=[
            "First, find the jump between two numbers.",
            "Next, add the same jump each time.",
            "Then, check the numbers you can already see.",
            "Going down? The rule is take away.",
        ],
    ),
    questions=[
        ("4, 8, 12, __, __", "16, 20"),
        ("3, 6, 9, __, __, 18", "12, 15"),
        ("12, 16, __, 24, __", "20, 28"),
        ("21, 24, __, __, 33", "27, 30"),
        ("40, 36, 32, __, __", "28, 24"),
        ("33, 30, __, __, 21", "27, 24"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six sequences, each one a little harder.",
        "- Find the jump first. Then keep it the same.",
        "- Numbers 5 and 6 go down. The rule is take away.",
        "",
        "DO:",
        "- 5 minutes. Numbers 5 and 6 are if time.",
        "- Reveal the answers one at a time and have students tick.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 6 counts back across a ten: 30 take away 3 is 27. That is",
        "renaming in reverse - 1 ten becomes 10 ones.",
    ],
)


# ======================================================================================
# Launch - 8 + 7 = 15, so 15 - 7 = 8 (the Level 2 fact the week stands on)
# ======================================================================================

def launch(prs):
    def draw(sl):
        def train():
            K.cubes(sl, 1.10, 2.35, (8, 7), cell=0.46)
            textbox(sl, 1.10, 2.86, 3.68, 0.40, "8 orange", size=17, bold=True,
                    color=ORANGE, align=PP_ALIGN.CENTER)
            textbox(sl, 4.78, 2.86, 3.22, 0.40, "7 blue", size=17, bold=True,
                    color=BLUE, align=PP_ALIGN.CENTER)

        def take():
            K.cubes(sl, 1.10, 4.10, (8,), cell=0.46)
            textbox(sl, 4.90, 4.02, 3.40, 0.62, "7 blue taken away", size=19,
                    bold=True, color=RED)

        return [
            capture(sl, train),
            capture(sl, lambda: K.equation(sl, 8.55, 2.25, ["8", "+", "7", "=", "15"],
                                           size=34)),
            capture(sl, take),
            capture(sl, lambda: K.equation(sl, 8.55, 4.00, ["15", "-", "7", "=", "8"],
                                           size=34)),
            capture(sl, lambda: PV.rule_banner(
                sl, 1.10, 5.55, 11.20,
                "Taking away the 7 undoes adding the 7. We are back to 8.",
                size=22, h=0.72)),
        ]

    return K.reveal_slide(
        prs, "Joining and Taking Apart", "materials", draw,
        [
            "SAY:",
            "- Here is a cube train. 8 orange and 7 blue.",
            "- How many altogether? Count on from 8 with me: 9, 10 ... 15.",
            "- Now I take the 7 blue cubes off. How many are left?",
            "- Taking away the 7 undid adding the 7.",
        ],
        ["the cube train, 8 orange and 7 blue.",
         "8 + 7 = 15.",
         "the 7 blue cubes taken off, 8 left.",
         "15 - 7 = 8.",
         "the big idea: taking away undoes adding."],
        [
            "DO:",
            "- Build the train with real connecting cubes and snap the 7 off.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember this from earlier years; if it feels new,",
            "that is okay - we build it together. This is the Level 2 fact the",
            "whole week stands on.",
        ],
        prompt="Watch the cubes. What happens to the 7?",
    )


# ======================================================================================
# Vocabulary - inverse, fact family
# ======================================================================================

def mini_inverse(sl, cx, top, cw, ch):
    x = cx - 1.60
    K.chain(sl, x, top + 0.60, [8, 15], ["+ 7"], box_w=1.00, arrow_w=1.20,
            h=0.62, size=24)
    K.chain(sl, x, top + 1.62, [8, 15], ["- 7"], box_w=1.00, arrow_w=1.20,
            h=0.62, size=24, direction="left")


def mini_family(sl, cx, top, cw, ch):
    AL.ppw_bar(sl, cx - 1.70, top + 0.45, 3.40, 15, 8, 7, h=0.52, size=22)
    textbox(sl, cx - 2.00, top + 1.80, 4.00, 0.50, "3 numbers, 4 facts", size=20,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Inverse. An inverse undoes. Add 7, then take 7 away - back to 8.",
    "- Fact family. Three numbers that make four facts.",
    "",
    "DO:",
    "- Everyone, together, on three: inverse. Then: fact family.",
    "",
    "TEACHER NOTES:",
    "Inverse is the word for the whole week. Tomorrow it does the same job for",
    "multiplication and division.",
]


def vocab_inverse(prs):
    def example(sl, x, y, w, h):
        K.chain(sl, x + 0.40, y + 0.70, [8, 15, 8], ["+ 7", "- 7"], box_w=1.00,
                arrow_w=1.20, h=0.70, size=26)
        textbox(sl, x + 0.20, y + 1.70, 4.90, 0.50, "Back where we started.",
                size=19, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        K.chain(sl, x + 0.40, y + 0.70, [8, 15, 7], ["+ 7", "- 8"], box_w=1.00,
                arrow_w=1.20, h=0.70, size=26)
        textbox(sl, x + 0.20, y + 1.70, 4.90, 0.50, "Take 8 does not undo add 7.",
                size=19, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Inverse",
        "An inverse is the operation that undoes another one. Subtraction undoes "
        "addition.",
        ["Add 7, then take away 7.", "We land back on 8."],
        ["Add 7, then take away 8.", "We land on 7, not 8 - it did not undo."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An inverse undoes. Take away undoes add. Add undoes take away.",
            "- Look at the example. 8, add 7 is 15, take away 7 is 8 again.",
            "- Now the non-example. Add 7, then take away 8. Where do we land?",
            "- 7. It did not undo, because we took away a different number.",
            "",
            "DO:",
            "- Turn and tell your partner: what undoes add 10? Voices off when",
            "  you hear the clap.",
            "",
            "TEACHER NOTES:",
            "The test is always: do we land back where we started?",
        ],
    )


def vocab_family(prs):
    def example(sl, x, y, w, h):
        AL.ppw_bar(sl, x + 0.30, y + 0.20, 2.60, 24, 16, 8, h=0.50, size=20)
        AL.fact_lines(sl, x + 3.15, y + 0.06, 2.10,
                      ["16 + 8 = 24", "8 + 16 = 24", "24 - 8 = 16", "24 - 16 = 8"],
                      size=19, gap=0.44)

    def nonexample(sl, x, y, w, h):
        AL.fact_lines(sl, x + 1.20, y + 0.30, 3.00, ["16 + 8 = 24", "24 - 6 = 18"],
                      size=24, gap=0.62)
        textbox(sl, x + 0.20, y + 1.70, 4.90, 0.60,
                "Different numbers - not one family.", size=19, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Fact family",
        "A fact family is the set of facts made from the same three numbers: two "
        "add facts and two take-away facts.",
        ["16, 8 and 24 make four facts.", "The whole is first in every take-away."],
        ["16 + 8 = 24 and 24 - 6 = 18.", "The 6 and 18 do not belong."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A fact family uses the same three numbers every time.",
            "- 16 and 8 are the parts. 24 is the whole.",
            "- Point to the take-away facts. What number do they start with?",
            "- The whole. Every take-away fact starts with the whole.",
            "",
            "DO:",
            "- Everyone, together, on three: the whole comes first.",
            "",
            "TEACHER NOTES:",
            "The non-example shares one fact but brings in new numbers. A family",
            "never brings in a new number.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

FACTS_24 = ["16 + 8 = 24", "8 + 16 = 24", "24 - 8 = 16", "24 - 16 = 8"]


def i_do_1(prs):
    def base(sl):
        AL.ppw_bar(sl, 0.95, 2.45, 5.50, 24, 16, 8, h=0.62, size=26,
                   whole_label="whole", a_label="part", b_label="part")

    def fact(index):
        return lambda sl: textbox(sl, 1.60, 4.40 + index * 0.56, 4.40, 0.52,
                                  FACTS_24[index], size=28, bold=True,
                                  color=BLACK if index < 2 else BLUE)

    return K.step_slide(
        prs, "I Do: One Bar, Four Facts", "teacher", base,
        [
            {"text": "Add the parts: 16 + 8 = 24.", "label": "add the parts.",
             "draw": fact(0)},
            {"text": "Swap the parts. The whole stays 24.", "label": "swap the parts.",
             "draw": fact(1)},
            {"text": "Start at the whole. Take away a part: 24 - 8 = 16.",
             "label": "the first take-away fact.", "draw": fact(2)},
            {"text": "Take away the other part: 24 - 16 = 8.",
             "label": "the second take-away fact.", "draw": fact(3)},
        ],
        [
            "SAY:",
            "- Here is a bar. The whole is 24. The parts are 16 and 8.",
            "- First I add the parts. 16 and 8 make 24.",
            "- Adding works either way round, so 8 + 16 is 24 as well.",
            "- Now I undo it. I start at the whole and take a part away.",
            "- 24 take away 8 leaves 16. 24 take away 16 leaves 8.",
        ],
        [
            "DO:",
            "- Point at the bar each time you say whole or part.",
            "",
            "TEACHER NOTES:",
            "Blue is used for the take-away facts so students see two pairs.",
            "VC2M3A01: facts connected to a part-part-whole model.",
        ],
        prompt="One bar, three numbers. How many facts can we write?",
        final=("3 numbers make 4 facts.", 24),
        final_label="the rule for the family.",
    )


def i_do_2(prs):
    slots = {}

    def base(sl):
        eq = K.equation(sl, 0.95, 2.05, ["27", "+", None, "=", "63"], size=36,
                        box_w=1.15, h=0.90, centre_w=5.60)
        slots["box"] = eq["slots"][0]

    def bar(sl):
        AL.ppw_bar(sl, 0.95, 3.15, 5.50, 63, 27, 36, hide="b", h=0.52, size=22)

    def line(sl):
        K.jump_line(sl, 1.15, 6.05, 5.00, ["27", "30", "60", "63"])

    def jumps(sl):
        for start, caption in ((0, "+3"), (1, "+30"), (2, "+3")):
            K.jump(sl, 1.15, 6.05, 5.00, 4, start, start + 1, caption)

    def total(sl):
        textbox(sl, 0.95, 4.35, 5.50, 0.48, "3 + 30 + 3 = 36", size=22, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)
        K.fill(sl, slots["box"], "36", size=32)

    return K.step_slide(
        prs, "I Do: Undo It to Find the Box", "teacher", base,
        [
            {"text": "63 is the whole. 27 is a part. The box is the other part.",
             "label": "the bar - the box is a part.", "draw": bar},
            {"text": "Undo + 27. Count on from 27 to 63.",
             "label": "the empty number line, 27 to 63.", "draw": line},
            {"text": "Jump to the next ten, then by tens, then to 63.",
             "label": "the three jumps.", "draw": jumps},
            {"text": "Add the jumps: 3 + 30 + 3 = 36.",
             "label": "the jumps added, and 36 in the box.", "draw": total},
        ],
        [
            "SAY:",
            "- 27 add something makes 63. What is in the box?",
            "- The box is a part. 63 is the whole. So I undo the add.",
            "- I count on from 27. Jump 3 to 30. Jump 30 to 60. Jump 3 to 63.",
            "- 3 and 30 and 3 is 36. So the box is 36.",
            "- I check by adding: 27 + 36 = 63. Yes.",
        ],
        [
            "DO:",
            "- Draw the empty number line on the board as each jump lands.",
            "",
            "TEACHER NOTES:",
            "This is the elaboration's example (27 + box = 63). Counting on is the",
            "same as 63 - 27; both undo the + 27.",
        ],
        prompt="27 + " + BOX + " = 63. Undo the adding.",
        final=("Check: 27 + 36 = 63", 24),
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "15 - 6 = 9"), ("B", "9 - 6 = 3"), ("C", "6 - 15 = 9"),
               ("D", "15 + 6 = 21")]

    def draw(sl):
        centres = AL.option_row(sl, options, y=2.25, size=24)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[0][0], centres[0][1], 2.85,
                                         1.20)]
                    + PV.answer_banner(sl, 0.80, 3.48, 5.50,
                                       "A - same three numbers.", size=21, h=0.62)),
            capture(sl, lambda: [
                AL.ppw_shapes(AL.ppw_bar(sl, 6.75, 3.50, 5.55, 15, 9, 6, h=0.50,
                                         size=22)),
                textbox(sl, 6.75, 4.70, 5.55, 0.46,
                        "Take-aways start at the whole: 15.", size=19, bold=True,
                        color=CHALK)]),
        ]

    return hinge(
        prs, "Which fact is in the family?",
        "9 + 6 = 15. Which fact belongs to the same family? Show A, B, C or D.",
        draw,
        "Starting a take-away with a part",
        "Students who pick C have the right three numbers but start with a part. "
        "They know a family shares its numbers, so any order looks right. In a "
        "fact family every take-away starts with the whole. 6 take away 15 "
        "cannot leave 9.",
        [
            "SAY:",
            "- 9 + 6 = 15. Which fact is in the same family?",
            "- 10 seconds of think time. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "- Cold call one A: How do you know? I know it is A because ...",
            "",
            "CLICK 1 - the answer, A.",
            "CLICK 2 - the bar: 15 is the whole, 9 and 6 are the parts.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        K.cubes(sl, 1.10, 2.30, (8, 7), cell=0.46)
        AL.ppw_bar(sl, 1.10, 3.35, 6.90, 15, 8, 7, h=0.58, size=24,
                   whole_label=None)
        AL.fact_lines(sl, 8.70, 2.25, 3.80,
                      ["8 + 7 = 15", "7 + 8 = 15", "15 - 7 = 8", "15 - 8 = 7"],
                      size=28, gap=0.62)
        textbox(sl, 0.95, 5.05, 11.60, 1.30,
                ["The whole is the whole train: 15 cubes.",
                 "A take-away fact starts with all 15, then takes one colour off.",
                 "So it is 15 - 7 or 15 - 8. Never 7 - 15."],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "The Whole Comes First",
        "Same three numbers. The take-aways start with the whole.",
        draw,
        [
            "SAY:",
            "- Here are 15 cubes. 8 orange and 7 blue.",
            "- Add the colours: 8 + 7 = 15. Or 7 + 8 = 15.",
            "- To take away, I start with all 15 cubes. I take the blue off.",
            "- 15 - 7 = 8. Then 15 - 8 = 7.",
            "",
            "DO:",
            "- Snap real cubes apart as you say each take-away fact.",
            "- Then try 9 + 6 = 15 together on whiteboards.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    slots = {}

    def base(sl):
        textbox(sl, 0.95, 2.02, 5.70, 1.10,
                ["Mia had some stickers. She gave 18 away.",
                 "Now she has 25. How many did she start with?"],
                size=19, bold=True, color=BLACK, space_after=4)

    def sentence(sl):
        eq = K.equation(sl, 0.95, 3.20, [None, "-", "18", "=", "25"], size=32,
                        box_w=1.10, h=0.82, centre_w=5.60)
        slots["box"] = eq["slots"][0]

    def bar(sl):
        AL.ppw_bar(sl, 0.95, 4.30, 5.50, 43, 25, 18, hide="whole", h=0.52,
                   size=22, a_label="left", b_label="given away")

    def undo(sl):
        textbox(sl, 0.95, 5.80, 5.60, 0.50, "25 + 10 = 35.  35 + 8 = 43.",
                size=22, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def answer(sl):
        K.fill(sl, slots["box"], "43", size=30)

    return K.step_slide(
        prs, "We Do: Mia's Stickers", "turntalk", base,
        [
            {"text": "Write a number sentence. The start is the box.",
             "label": "box - 18 = 25.", "draw": sentence},
            {"text": "The start is the whole. 25 and 18 are the parts.",
             "label": "the bar.", "draw": bar},
            {"text": "Undo take away 18: add 18 back on to 25.",
             "label": "25 + 18 in two jumps.", "draw": undo},
            {"text": "Write 43 in the box.", "label": "43 in the box.",
             "draw": answer},
        ],
        [
            "SAY:",
            "- Read the story with me. We do not know the start. That is the box.",
            "- ASK: What number sentence matches? 15 seconds, then turn and tell.",
            "  I think it is ... because ...",
            "- She gave 18 away, so the start is the whole. 25 and 18 are parts.",
            "- ASK: How do we undo take away 18? Boards: write the undo.",
            "  Write it... Chin it... Show me. EXPECT: 25 + 18.",
            "- 25 add 10 is 35, add 8 is 43. She started with 43.",
        ],
        [
            "DO:",
            "- Cold call one board: How do you know it is add? Do you agree? Add",
            "  one thing.",
            "",
            "TEACHER NOTES:",
            "This is the elaboration's Peter's money problem with smaller numbers:",
            "box - 375 = 158 is solved by 375 + 158.",
        ],
        prompt="Turn and talk at each step.",
        final=("Check: 43 - 18 = 25. Mia started with 43.", 20),
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "86"), ("B", "18"), ("C", "22"), ("D", "28")]

    def draw(sl):
        textbox(sl, 0.95, 1.62, 11.20, 0.70, "34 + " + BOX + " = 52", size=34,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        centres = AL.option_row(sl, options, y=2.62, h=0.90, size=30)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[1][0], centres[1][1], 2.85,
                                         1.10)]
                    + PV.answer_banner(sl, 0.80, 3.95, 5.50, "B - 18", size=24,
                                       h=0.62)),
            capture(sl, lambda: (
                K.jump_line(sl, 7.00, 4.78, 5.20, ["34", "40", "50", "52"])["line"]
                + K.jump(sl, 7.00, 4.78, 5.20, 4, 0, 1, "+6")
                + K.jump(sl, 7.00, 4.78, 5.20, 4, 1, 2, "+10")
                + K.jump(sl, 7.00, 4.78, 5.20, 4, 2, 3, "+2")
                + [textbox(sl, 0.80, 4.70, 5.50, 0.46, "6 + 10 + 2 = 18",
                           size=22, bold=True, color=GREEN,
                           align=PP_ALIGN.CENTER)])),
        ]

    return hinge(
        prs, "What goes in the box?", None, draw,
        "Adding the numbers you can see",
        "Students who pick A see the plus sign and add 34 and 52. But 52 is the "
        "whole and the box is a part, so the answer must be smaller than 52. "
        "Ask: is 34 + 86 equal to 52? Undo the add by counting on from 34.",
        [
            "SAY:",
            "- 34 add something equals 52. What goes in the box?",
            "- 15 seconds. Write the letter.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Scan for A. Cold call one B: How do you know?",
            "",
            "CLICK 1 - the answer, B.",
            "CLICK 2 - counting on from 34 to 52: 6, 10 and 2.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Below 60 percent - teach the re-teach slide to everyone next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        K.equation(sl, 0.95, 2.10, ["9", "+", "6", "=", "15"], size=36,
                   centre_w=5.60)
        AL.ppw_bar(sl, 0.95, 3.30, 5.50, 15, 9, 6, h=0.56, size=24)
        K.jump_line(sl, 7.20, 3.85, 5.00, ["9", "10", "15"],
                    jumps=[(0, 1, "+1"), (1, 2, "+5")], label_size=20)
        textbox(sl, 7.20, 4.45, 5.00, 0.50, "1 + 5 = 6", size=24, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 5.10, 11.60, 1.30,
                ["9 + " + BOX + " = 15. The box is a part, so it is smaller than 15.",
                 "Count on from 9: 1 to make 10, then 5 more to 15.",
                 "1 + 5 = 6. Check: 9 + 6 = 15."],
                size=20, color=BLACK, space_after=5)

    return reteach(
        prs, "Counting On to Find a Part",
        "The box is a part. Count on from the part you know.",
        draw,
        [
            "SAY:",
            "- 9 add something makes 15. The box is a part.",
            "- Count on from 9. 1 jump to 10. 5 more jumps to 15.",
            "- 1 and 5 is 6. So 9 + 6 = 15.",
            "",
            "DO:",
            "- Count on with fingers or a ten frame. Then try 8 + box = 14.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_p1(sl, x, y, w, h):
    AL.ppw_bar(sl, x + 0.05, y + 0.12, 1.75, 15, 8, 7, h=0.34, size=14)
    AL.fact_lines(sl, x + 1.95, y + 0.02, 1.70,
                  ["8 + 7 = 15", "15 - 7 = 8", "15 - 8 = 7"], size=14, gap=0.33)


def _worked_p2(sl, x, y, w, h):
    AL.ppw_bar(sl, x + 0.05, y + 0.12, 1.75, 24, 16, 8, h=0.34, size=14)
    AL.fact_lines(sl, x + 1.95, y - 0.04, 1.70, FACTS_24, size=12, gap=0.24)


def _worked_p3(sl, x, y, w, h):
    K.mini_jumps(sl, x + 0.12, y - 0.04, 1.95, ["27", "30", "60", "63"],
                 ["+3", "+30", "+3"], size=11)
    textbox(sl, x + 2.18, y + 0.08, w - 2.18, 0.80,
            ["27 + " + BOX + " = 63", BOX + " = 36"], size=13, bold=True,
            color=GREEN, space_after=6, wrap=False)


PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, read the fact.", "Next, find the whole.",
               "Then, take a part away."],
     "worked": _worked_p1, "ex_h": 1.36,
     "questions": [("6 + 8 = 14. So 14 - 8 = " + BOX, "6"),
                   ("9 + 7 = 16. So 16 - 9 = " + BOX, "7"),
                   (BOX + " + 5 = 12", "7, because 12 - 5 = 7")]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, add the parts.", "Next, swap the parts.",
               "Then, write 2 take-aways."],
     "worked": _worked_p2, "ex_h": 1.36,
     "questions": [("Parts 27 and 9: 4 facts", "36 - 9 = 27, 36 - 27 = 9"),
                   ("Parts 45 and 18: 4 facts", "63 - 18 = 45, 63 - 45 = 18"),
                   ("Whole 70, part 26: 4 facts", "70 - 26 = 44, 70 - 44 = 26")]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, find the whole.", "Next, count on to undo.",
               "Then, check by adding."],
     "worked": _worked_p3, "ex_h": 1.36,
     "questions": [("38 + " + BOX + " = 65", "27"),
                   (BOX + " + 46 = 81", "35"),
                   (BOX + " - 24 = 39", "63  (39 + 24)")]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Undo It", PARTS,
        [
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every part has a worked example. Copy how it is set out.",
            "- Part 2: the take-away facts start with the whole.",
            "- Part 3: count on from the part you know, then check by adding.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Cubes on the tables.",
            "- Enabling Scaffold for anyone who needs the bars drawn.",
            "- Reveal answers one part at a time so students self-check.",
            "",
            "CLICK 1 to 9 - the answers to (a) to (i), one at a time.",
            "",
            "TEACHER NOTES:",
            "Part 2 answers show the take-away facts; the add facts are the parts",
            "added both ways (27 + 9 = 36, 9 + 27 = 36, and so on).",
            "",
            "WATCH FOR:",
            "- (i) answered as 15. The box is the start, so it is the whole: add",
            "  24 back on to 39.",
        ],
        top_line="Work in your grid book. Start with Part 1, then Parts 2 and 3.",
    )


def _worked_ext(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.36, "Think of a number. Add 25. Take away 10. I get 40.",
            size=14, bold=True, color=BLACK)
    K.chain(sl, x + 0.05, y + 0.82, [None, "", 40], ["+ 25", "- 10"], box_w=1.00,
            arrow_w=1.05, h=0.62, size=22)
    K.chain(sl, x + 0.05, y + 1.92, [25, 50, 40], ["- 25", "+ 10"], box_w=1.00,
            arrow_w=1.05, h=0.62, size=22, op_color=GREEN, direction="left")
    textbox(sl, x, y + 2.58, w, 0.30, "Undo backwards: 40 + 10 = 50, 50 - 25 = 25.",
            size=14, bold=True, color=GREEN)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, draw the chain.", "Next, start at the end. Go backwards.",
         "Then, undo each step. Add undoes take away."],
        _worked_ext,
        [
            ("I add 36, then take away 12. I get 50. What was my number?",
             "26  (50 + 12 = 62, then 62 - 36 = 26)"),
            ("Peter spent $375. He has $158 left. How much did he have at the "
             "start?", "$533  (" + BOX + " - 375 = 158, so 158 + 375)"),
            (BOX + " × 4 = 36. Undo the × 4. What is the box? Explain.",
             "9. 36 " + "÷" + " 4 = 9, because divide undoes multiply."),
        ],
        [
            "SAY:",
            "- The Extension is for when Parts 1 to 3 are done.",
            "- The worked example is new: two steps, undone backwards.",
            "- The last one undoes a times. That is tomorrow's lesson.",
            "",
            "DO:",
            "- Extension sheet for students who finish these.",
            "",
            "CLICK 1 to 3 - the answers to (j) to (l), one at a time.",
            "",
            "TEACHER NOTES:",
            "(l) is the Level 5 move (VC2M5A01): multiplication and division are",
            "inverses too. Accept any correct explanation that names the undo.",
            "",
            "WATCH FOR:",
            "- (j) undone in the other order (50 - 36, then + 12) still gives 26,",
            "  because adds and take-aways can swap order. Ask for a forwards check.",
        ],
        blurb="Level 5: undo in reverse",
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
        "- This week is about finding missing numbers.",
        "- Today: addition and subtraction undo each other.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 1 of 4. Connecting cubes on the front bench, and",
        "whiteboards out. Decision points today: Hinge 1 (the whole comes first)",
        "and Hinge 2 (the box is a part).",
    ],
    review_focus="Place Value: Partitioning Numbers",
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
    launch_title="Prior Knowledge: Facts to 20",
    launch_materials="Connecting cubes: 8 of one colour, 7 of another",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes. I need the cubes.",
        "",
        "DO:",
        "- Snap 8 orange and 7 blue cubes into one train before the lesson.",
    ],
    launch=launch,
    intention="We are learning to use addition and subtraction to undo each other "
              "and find a missing number.",
    criteria=["I can use an add fact to write a take-away fact.",
              "I can write the fact family for a part-part-whole bar.",
              "I can undo to find a missing number."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is the Level 2 fact (8 + 7 = 15, so 15 - 7 = 8) and is",
        "reachable for everyone. Criterion 3 is the new move.",
    ],
    word_a="Inverse",
    word_b="Fact family",
    mini_a=mini_inverse,
    mini_b=mini_family,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_inverse,
    vocab_b=vocab_family,
    explore_title="Addition and Subtraction Undo Each Other",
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
    exit_questions=("45 + " + BOX + " = 72. What is the box?",
                    "Write the fact family for 18, 9 and 27."),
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
        "Answers: 27 (count on 45 to 50 to 70 to 72: 5 + 20 + 2). 9 + 18 = 27,",
        "18 + 9 = 27, 27 - 9 = 18, 27 - 18 = 9.",
        "",
        "WATCH FOR:",
        "- 117 on question 1 - added the numbers. Note names and take them",
        "  through the 'Counting On to Find a Part' re-teach during tomorrow's",
        "  Launch.",
    ],
    reflect_criteria=["I can use an add fact to write a take-away fact.",
                      "I can write the fact family for a bar.",
                      "I can find a missing number by undoing."],
    reflect_question="Turn and talk: how does undoing help you find the box?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner how undoing helps find the box.",
        "",
        "TEACHER NOTES:",
        "Looking for: the box is a part or the whole, and the inverse undoes.",
        "Tomorrow: the same undo idea for multiplication and division.",
    ],
)

# The Reflect slide repeats the success criteria word for word.
SESSION_1["reflect_criteria"] = SESSION_1["criteria"]
