"""
Session 3 - Multiply in Columns and Rename (Year 3/4, Term 4 Week 4).

Core: VC2M3N05 - multiply one- and two-digit numbers using arrays and diagrams;
VC2M4N06 - place value partitioning and an area model (16 x 4 = 40 + 24), then
a written strategy; VC2M4N05 - 10 x 4 = 40, the place value of the tens part;
VC2M4A02 - facts to 10 x 10 applied to larger numbers.

Floor: VC2M2N05 - arrays and partitioning to multiply by one digit (3 x 12).
Ceiling: VC2M5N06 - larger numbers by one digit (253 x 4), checked by doubling
and by estimating.

The sequence is concrete to abstract inside the lesson: array (Launch), area
model, extended set-out (I Do 1), short set-out with renaming (I Do 2). Hinge 1
checks the partition; Hinge 2 checks adding the renamed tens.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture, textbox,
)
import _alg_vis as AL
import _frac_vis as V
import _va_vis as VA
from _va_vis import alg_slide, mini_set_out, option_row, ring, step_at
from _va_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)


# ======================================================================================
# Daily Review - place value: rename and regroup numbers
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Rename Numbers",
        "The same number can be named in different ways. Fill the gap.",
        [
            {"q": "352 = 3 hundreds, __ tens, 2 ones", "a": "5 tens"},
            {"q": "352 = __ tens, 2 ones", "a": "35 tens"},
            {"q": "1574 = __ hundreds, 7 tens, 4 ones", "a": "15 hundreds"},
            {"q": "24 tens = __", "a": "240"},
        ],
        [
            "SAY:",
            "- Daily Review. Place value: renaming numbers.",
            "- 352 is 3 hundreds, 5 tens and 2 ones. But the 3 hundreds are also",
            "  30 tens, so 352 is 35 tens and 2 ones too.",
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
            "1574 as 15 hundreds is the example from the brief. Number 4 is today's",
            "move in reverse: in multiplying we will get 24 tens and rename them.",
            "",
            "WATCH FOR:",
            "- Number 2: boards showing 5 tens. Ask: where did the 3 hundreds go?",
        ],
        question_size=23,
        answer_size=24,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Add and Subtract in Columns",
        [
            {"q": "368 + 257", "a": "625"},
            {"q": "642 - 358", "a": "284. Check: 284 + 358 = 642"},
        ],
        [
            "SAY:",
            "- Do Now. One add and one take away from this week.",
            "- Set each out in columns. Check the take away by adding.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- 3 minutes. Scan boards before each click.",
            "",
            "CLICK 1 - 625.",
            "CLICK 2 - 284 and the check.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Sessions 1 and 2. Both rename twice. Any student",
            "who misses both goes to the Enabling Scaffold group today.",
        ],
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 9
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 9"

FLUENCY_MODEL = dict(
    title="I Do: Counting in Nines",
    icon_name="teacher",
    prompt="Watch the tens and the ones. What do you notice?",
    items=[9, 18, 27, 36, 45, 54, 63, 72, 81, 90],
    step_text="+9",
    steps=[
        {"show": [0, 1], "flag": 1,
         "text": "Start at 9. 9 + 9 is 18 ones. Rename 10 ones as 1 ten: 18."},
        {"show": [2, 3, 4],
         "text": "27, 36, 45. Adding 9 is adding 10, then taking 1 away."},
        {"show": [5, 6, 7, 8, 9], "text": "54, 63, 72, 81, 90."},
    ],
    rule="Pattern: the tens go up 1, the ones go down 1. The digits add to 9.",
    note_lines=[
        "SAY:",
        "- These are the multiples of 9. Count with me.",
        "- 9. 9 and 9 more is 18 ones. 10 of them become 1 ten: 18.",
        "- A quick way: add 10, then take 1. 18, 27, 36, 45.",
        "- All the way to 90. Look at the tens and the ones. What do you see?",
        "",
        "DO:",
        "- Choral count each box as it appears: everyone, together, on three.",
        "",
        "CLICK 1 - 9 and 18, and the rename.",
        "CLICK 2 - 27, 36, 45.",
        "CLICK 3 - the rest of the sequence to 90.",
        "CLICK 4 - the pattern.",
        "",
        "TEACHER NOTES:",
        "Add 10, take 1 is the VC2M4A02 elaboration: 9 x 4 = 10 x 4 - 4.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Multiples of 9",
    icon_name="whiteboard",
    items=[9, 18, None, 36, 45, None, 63, None, 81, 90],
    step_text="+9",
    prompt="Write the three missing numbers on your whiteboard.",
    steps=[
        {"fill": [(2, "27")], "flag": 2,
         "text": "18 + 9: 8 ones + 9 ones is 17 ones. Rename 10 ones as 1 ten: 27."},
        {"fill": [(5, "54")], "text": "45 + 9 = 54. Add 10 to get 55, take 1: 54."},
        {"fill": [(7, "72")], "text": "63 + 9 = 72."},
    ],
    rule="Check: 2 + 7 = 9,  5 + 4 = 9,  7 + 2 = 9. The digits add to 9.",
    note_lines=[
        "SAY:",
        "- Your turn. Count in nines and fill the three red boxes.",
        "- Try add 10, take 1.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 27, 54 and 72.",
        "",
        "CLICK 1 - 27, and the rename.",
        "CLICK 2 - 54.",
        "CLICK 3 - 72.",
        "BEFORE CLICK 4 - boards: add the two digits of each answer. What do you get?",
        "CLICK 4 - the digit-sum check.",
        "",
        "WATCH FOR:",
        "- Boards showing 17 instead of 27 - the renamed ten was not counted.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 9",
    worked=dict(
        items=[144, 153, 162, None, None],
        step_text="+9",
        answers={3: "171", 4: "180"},
        caption="144, 153, 162, 171, 180",
        hints=[
            "First, find the jump: 153 - 144 = 9.",
            "Next, add 10, then take 1.",
            "Then, check: the digits add to 9.",
        ],
    ),
    questions=[
        ("9, 18, 27, __, __", "36, 45"),
        ("45, 54, __, __", "63, 72"),
        ("27, __, 45, __, 63", "36, 54"),
        ("72, 81, __, __", "90, 99"),
        ("99, 108, __, __", "117, 126"),
        ("Is 75 a multiple of 9?", "No: 72, then 81."),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Add 10, take 1. Check that the digits add to 9.",
        "- Number 5 goes past 100. 1 + 0 + 8 is 9 - the check still works.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 6: 7 + 5 is 12, not 9, so 75 is not a multiple of 9.",
        "99: 9 + 9 = 18, then 1 + 8 = 9 - add the digits again.",
    ],
)


# ======================================================================================
# Launch - Maryam's books: 4 x 16 as an array
# ======================================================================================

DOT, GAP = 0.30, 0.10


def launch(prs):
    ax, ay = 1.40, 2.75
    split_x = ax + 10 * (DOT + GAP) + 0.10

    def draw(sl):
        return [
            capture(sl, lambda: [AL.array(sl, ax, ay, 4, 16, dot=DOT, gap=GAP,
                                          split=10, split_gap=0.30),
                                 textbox(sl, ax - 0.75, ay, 0.60, 1.50, "4", size=26,
                                         bold=True, color=CHALK,
                                         anchor=MSO_ANCHOR.MIDDLE)]),
            capture(sl, lambda: [
                textbox(sl, ax, ay - 0.50, 10 * (DOT + GAP), 0.42, "10", size=24,
                        bold=True, color=ORANGE, align=PP_ALIGN.CENTER),
                textbox(sl, split_x + 0.10, ay - 0.50, 6 * (DOT + GAP), 0.42, "6",
                        size=24, bold=True, color=BLUE, align=PP_ALIGN.CENTER),
                textbox(sl, ax, ay + 1.62, 10 * (DOT + GAP), 0.46, "4 × 10 = 40",
                        size=24, bold=True, color=ORANGE, align=PP_ALIGN.CENTER),
                textbox(sl, split_x + 0.10, ay + 1.62, 6 * (DOT + GAP) + 0.40, 0.46,
                        "4 × 6 = 24", size=24, bold=True, color=BLUE,
                        align=PP_ALIGN.CENTER),
            ]),
            capture(sl, lambda: V.answer_banner(sl, 1.40, 4.95, 6.60,
                                                "40 + 24 = 64 books", size=28,
                                                h=0.70)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.80, 6.05, 11.90,
                "Split into tens and ones. Multiply each part. Add the parts.",
                size=20, h=0.66)),
        ]

    return built(
        prs, "Maryam's Books", "materials", draw,
        [
            "SAY:",
            "- Ariana read 16 books. Maryam read 4 times as many. How many did",
            "  Maryam read?",
            "- 4 times 16. Here it is as an array: 4 rows of 16.",
            "- 16 is a tricky number to times. But 16 is 10 and 6.",
            "- 4 times 10 is 40. 4 times 6 is 24. Add the parts: 64 books.",
            "- Turn and tell: why did splitting 16 make it easier?",
            "",
            "DO:",
            "- Build 4 rows of 16 with counters or draw it on grid paper.",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - 4 rows of 16.",
            "CLICK 2 - split into 10 and 6, and the two facts.",
            "CLICK 3 - the total.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "The readathon problem and 16 x 4 = 40 + 24 are both VC2M4N06 / N09",
            "elaborations. Some students may remember arrays from earlier years; if",
            "it feels new, that is okay - we build it together.",
            "The VC2M3N05 elaborations suggest First Nations stories of caring for",
            "Country/Place, such as turtle egg gathering, for multiplication number",
            "sentences. If your school has a local example from a respected source",
            "(ask your Koorie Engagement Support Officer), use it as this Launch.",
        ],
        prompt="Ariana read 16 books. Maryam read 4 times as many. How many?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def _split_bar(sl, x, y, w, tens, ones, h=0.56, size=22):
    tw = w * 0.66
    for bx, bw, value, fill in ((x, tw, tens, BLUE), (x + tw, w - tw, ones, ORANGE)):
        bar = add_shape(sl, MSO_SHAPE.RECTANGLE, bx, y, bw, h)
        bar.fill.solid()
        bar.fill.fore_color.rgb = fill
        bar.line.color.rgb = WHITE
        textbox(sl, bx, y, bw, h, str(value), size=size, bold=True, color=WHITE,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def mini_product(sl, cx, top, cw, ch):
    AL.array(sl, cx - 1.30, top + 0.25, 3, 5, dot=0.30, gap=0.12)
    textbox(sl, cx + 0.95, top + 0.30, 1.40, 1.10, ["3 × 5", "= 15"], size=20,
            bold=True, color=CHALK)
    textbox(sl, cx - 2.10, top + 1.70, 4.20, 0.40, "15 is the product", size=18,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def mini_partition(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.10, top + 0.20, 4.20, 0.50, "47", size=28, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    _split_bar(sl, cx - 1.80, top + 0.85, 3.60, 40, 7)
    textbox(sl, cx - 2.10, top + 1.60, 4.20, 0.40, "47 = 40 + 7", size=20,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Product. The answer when we multiply.",
    "- Partition. Split a number into parts, like tens and ones.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "Partition is the key move: we multiply the tens part and the ones part",
    "separately, then add.",
]


def vocab_product(prs):
    def example(sl, x, y, w, h):
        AL.array(sl, x + 0.40, y + 0.25, 3, 4, dot=0.38, gap=0.14)
        textbox(sl, x + 2.85, y + 0.25, 2.40, 1.70, ["3 × 4 = 12", "", "12 is the",
                                                     "product."],
                size=20, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.30, 5.10, 0.70, "3 + 4 = 7", size=34, bold=True,
                color=RED)
        textbox(sl, x + 0.10, y + 1.20, 5.10, 0.90,
                ["7 is a sum. We added,", "so it is not a product."], size=19,
                color=CHALK)

    return vocab_card(
        prs, "Product",
        "The answer when we multiply two numbers.",
        ["3 rows of 4 is 12.", "The product of 3 and 4 is 12."],
        ["Adding gives a sum,", "not a product."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Product. Say it with me.",
            "- The product is the answer when we multiply. 3 rows of 4 is 12.",
            "- Non-example: 3 plus 4 is 7. That is a sum, because we added.",
            "",
            "DO:",
            "- Ask: what is the product of 2 and 5? Choral answer on three.",
            "",
            "WATCH FOR:",
            "- Students who say product for any answer. Product means multiply.",
        ])


def vocab_partition(prs):
    def example(sl, x, y, w, h):
        _split_bar(sl, x + 0.40, y + 0.20, 4.50, 40, 7, h=0.62, size=24)
        textbox(sl, x + 0.10, y + 1.05, 5.10, 1.20,
                ["47 × 6 = 40 × 6 + 7 × 6", "= 240 + 42 = 282"], size=20,
                bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.25, 5.10, 0.70, "47 = 4 + 7 ?", size=34,
                bold=True, color=RED)
        textbox(sl, x + 0.10, y + 1.15, 5.10, 0.90,
                ["4 + 7 is only 11.", "The 4 is 4 tens: 40."], size=20,
                color=CHALK)

    return vocab_card(
        prs, "Partition",
        "Split a number into parts by place value, like tens and ones.",
        ["47 is 40 and 7.", "The parts add back to 47."],
        ["The 4 is not 4. It is 4 tens.", "The parts must add to 47."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Partition. Say it with me.",
            "- To partition 47 we split it into 40 and 7. The parts add back to 47.",
            "- Then 47 times 6 is 40 times 6 and 7 times 6, added.",
            "- Non-example: 47 is not 4 and 7. The 4 is in the tens - it is 40.",
            "",
            "DO:",
            "- Ask: partition 36. Write it... chin it... show me. Expect 30 + 6.",
            "",
            "TEACHER NOTES:",
            "This non-example is the error behind 812 for 23 x 4 in Hinge 1.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    ax, ay, aw, ah = 1.55, 2.55, 4.40, 1.25
    ex, ey, es = 2.15, 4.02, 0.56

    def draw(sl):
        area = {}
        ext = {}

        def make_area():
            area["p"] = VA.area_model(sl, ax, ay, aw, ah, 10, 6, 4, size=22)
        frame = capture(sl, make_area)
        products = area["p"]["products"]
        first = [s for s in frame if s not in products]

        def make_ext():
            ext["p"] = VA.ext_set_out(sl, ex, ey, 16, 4, scale=es)
        late = capture(sl, make_ext)
        p = ext["p"]
        frame_ext = p["frame"]
        return [
            first + step_at(sl, 6.65, 2.25, 1, "Partition 16 into 10 and 6. Draw a "
                            "rectangle for each part."),
            products + step_at(sl, 6.65, 3.10, 2, "Multiply each part: 10 × 4 = 40 "
                               "and 6 × 4 = 24."),
            frame_ext + p["ones_row"] + step_at(
                sl, 6.65, 3.95, 3, "Write it in columns. Ones first: 6 × 4 = 24."),
            p["tens_row"] + step_at(sl, 6.65, 4.80, 4, "Then the tens: 10 × 4 = 40."),
            p["total"] + step_at(sl, 6.65, 5.65, 5, "Add the parts: 24 + 40 = 64.")
            + V.answer_banner(sl, 6.65, 6.45, 6.05, "16 × 4 = 64", size=24, h=0.56),
        ] if late else []

    return built(
        prs, "I Do: Split, Multiply, Add", "teacher", draw,
        [
            "SAY:",
            "- Watch me. 16 times 4.",
            "- I partition 16 into 10 and 6, and draw a rectangle for each part.",
            "- 10 times 4 is 40. 6 times 4 is 24.",
            "- Now I write the same thing in columns. Ones first: 6 times 4 is 24.",
            "- Then the tens: 10 times 4 is 40. Add the parts: 64.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is 16 made of? 1 ten and 6 ones. So I multiply both parts.",
            "- The 1 in 16 is 1 ten, so it is 10 times 4, not 1 times 4.",
            "- Check it: 16 is between 10 and 20, so the answer is between 40 and",
            "  80. 64 makes sense.",
            "",
            "DO:",
            "- Draw the rectangle on the board as the slide builds.",
            "",
            "CHECK (mid-model): before click 2 - boards: what is 10 times 4? Write it... chin it... show me. Expect 40.",
            "",
            "CLICK 1 - the rectangle, split into 10 and 6.",
            "CLICK 2 - the two products.",
            "CLICK 3 - the columns: ones first.",
            "CLICK 4 - the tens part.",
            "CLICK 5 - add the parts.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. This is the extended set-out: every part product",
            "is written. The next I Do squeezes it into one line.",
        ],
        prompt="16 × 4. Partition 16, multiply each part, add.",
    )


def i_do_2(prs):
    return alg_slide(
        prs, "I Do: The Short Way", "teacher",
        ["", "4", "7"], ["", "", "6"], "×",
        [
            {"ring": 2, "text": "Ones first: 7 × 6 = 42 ones."},
            {"ans": (2, "2"), "above": {1: "4"}, "flag": "40 ones become 4 tens",
             "text": "42 ones is 4 tens and 2 ones. Write 2. Rename the 4 tens."},
            {"ring": 1, "text": "Tens: 4 tens × 6 = 24 tens."},
            {"ans": [(1, "8"), (0, "2")], "flag": "28 tens = 2 hundreds, 8 tens",
             "text": "Add the renamed 4 tens: 28 tens. Write 2 hundreds, 8 tens."},
            {"text": "Check: 47 is about 50. 50 × 6 = 300. 282 is close."},
        ],
        "47 × 6 = 282",
        [
            "SAY:",
            "- Now the short way. Watch me. 47 times 6.",
            "- Ones first: 7 times 6 is 42 ones.",
            "- 42 ones is 4 tens and 2 ones. I write the 2 and rename the 4 tens.",
            "- Tens: 4 tens times 6 is 24 tens. Add the 4 renamed tens: 28 tens.",
            "- 28 tens is 2 hundreds and 8 tens. 282.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- When do I add the renamed tens? After I multiply, not before.",
            "- Is this the same as the long way? 7 x 6 = 42 and 40 x 6 = 240.",
            "  42 + 240 = 282. Yes.",
            "- Check it: about 50 times 6 is 300. 282 makes sense.",
            "",
            "DO:",
            "- Write the extended set-out beside it on the board so students see",
            "  the same 42 and 240 inside the short one.",
            "",
            "CHECK (mid-model): before click 4 - boards: 24 tens and 4 renamed tens make how many tens? Expect 28.",
            "",
            "CLICK 1 - the ones.",
            "CLICK 2 - write 2, rename 4 tens.",
            "CLICK 3 - the tens.",
            "CLICK 4 - add the renamed tens, write 28.",
            "CLICK 5 - the estimate check.",
            "CLICK 6 - the answer.",
            "",
            "TEACHER NOTES:",
            "Success criterion 3. Multiply first, then add the renamed tens - the",
            "opposite order is the most common slip.",
        ],
        prompt="47 × 6. Multiply the ones, rename, then multiply the tens.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "812"), ("B", "92"), ("C", "27"), ("D", "82")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        area = {}

        def make():
            area["p"] = VA.area_model(sl, 8.60, 3.78, 3.60, 0.95, 20, 3, 4, size=18)
        shapes = capture(sl, make)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "B - 23 × 4 = 92",
                                      size=24, h=0.62)),
            shapes + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                              ["20 × 4 = 80.  3 × 4 = 12.",
                               "80 + 12 = 92."], size=18, bold=True, color=CHALK)],
        ]

    return hinge(
        prs, "23 × 4 = ?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Writing the parts side by side",
        "Students who choose A work out 2 × 4 = 8 and 3 × 4 = 12, then write them "
        "next to each other. But the 2 is 2 tens, so it is 20 × 4 = 80. The parts "
        "must be added: 80 + 12 = 92. D forgets the ten inside the 12.",
        [
            "SAY:",
            "- 23 times 4. Which answer is right?",
            "- Partition 23 first. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Ds.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the area model: 80 and 12.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the short way.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        AL.array(sl, 1.10, 2.55, 3, 12, dot=0.34, gap=0.12, split=10, split_gap=0.30)
        textbox(sl, 1.10, 2.08, 4.50, 0.40, "10", size=22, bold=True, color=ORANGE,
                align=PP_ALIGN.CENTER)
        textbox(sl, 5.85, 2.08, 1.00, 0.40, "2", size=22, bold=True, color=BLUE,
                align=PP_ALIGN.CENTER)
        textbox(sl, 7.60, 2.45, 4.80, 1.40,
                ["3 rows of 12.", "12 + 12 + 12 = 36"], size=22, bold=True,
                color=CHALK, space_after=8)
        textbox(sl, 0.95, 4.15, 11.40, 1.60,
                ["Split 12 into 10 and 2.",
                 "3 × 10 = 30.   3 × 2 = 6.",
                 "Add the parts: 30 + 6 = 36."],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "3 × 12 = 36", size=26, h=0.66)

    return reteach(
        prs, "Split the Array",
        "An array shows groups. Split it into tens and ones to multiply.",
        draw,
        [
            "SAY:",
            "- 3 rows of 12. We could add 12 three times: 36.",
            "- Or split each row into 10 and 2.",
            "- 3 times 10 is 30. 3 times 2 is 6. 30 and 6 is 36.",
            "",
            "DO:",
            "- Students build 3 rows of 12 with counters and split it.",
            "- Try next on boards: 4 x 13. Expect 40 + 12 = 52.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return alg_slide(
        prs, "We Do: The Buses", "turntalk",
        ["", "3", "6"], ["", "", "5"], "×",
        [
            {"ring": 2, "ans": (2, "0"), "above": {1: "3"},
             "flag": "30 ones become 3 tens",
             "text": "I do the ones: 6 × 5 = 30 ones. Write 0, rename 3 tens."},
            {"ring": 1, "text": "Boards: 3 tens × 5. Then add the renamed tens."},
            {"ans": [(1, "8"), (0, "1")], "flag": "18 tens = 1 hundred, 8 tens",
             "text": "3 × 5 = 15 tens. Add 3: 18 tens. Write 1 hundred, 8 tens."},
            {"text": "Boards: estimate to check. 36 is about 40."},
            {"text": "40 × 5 = 200. 180 is close. It makes sense."},
        ],
        "180 people.  36 × 5 = 180",
        [
            "SAY:",
            "- A bus holds 36 people. How many people fit on 5 full buses?",
            "- Turn and tell: which operation? Times - 5 equal groups of 36.",
            "- I will do the ones. 6 times 5 is 30 ones. Write 0, rename 3 tens.",
            "- Your turn: 3 tens times 5, then add the renamed tens. Write it...",
            "  chin it... show me.",
            "- Now estimate to check. Write it... chin it... show me.",
            "",
            "DO:",
            "- After the tens, cold call: How do you know it is 18 tens? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... tens because ...",
            "",
            "CLICK 1 - the ones, done by the teacher.",
            "CLICK 2 - students work the tens.",
            "CLICK 3 - the tens answer.",
            "CLICK 4 - students estimate.",
            "CLICK 5 - the estimate.",
            "CLICK 6 - the answer.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher does the first column, students do",
            "the rest. Boards showing 150 forgot to add the renamed 3 tens; boards",
            "showing 1530 wrote both products side by side.",
        ],
        prompt="A bus holds 36 people. How many people fit on 5 full buses?",
        answer_size=22,
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "154"), ("B", "174"), ("C", "1524"), ("D", "61")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "B - 58 × 3 = 174",
                                      size=24, h=0.62)),
            capture(sl, lambda: mini_set_out(
                sl, 9.30, 3.40, ["", "5", "8"], ["", "", "3"], "×",
                above={1: "2"}, answer=["1", "7", "4"], scale=0.55)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["8 × 3 = 24: write 4, rename 2 tens.",
                            "5 × 3 = 15 tens. Add 2: 17 tens."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "58 × 3 = ?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Forgetting to add the renamed tens",
        "Students who choose A multiply both columns correctly but never add the 2 "
        "tens they renamed, so 15 tens stays 15. The small renamed digit is added "
        "after the tens are multiplied. C writes both products side by side.",
        [
            "SAY:",
            "- 58 times 3. Which answer is right?",
            "- Set it out the short way. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the set-out, with the renamed tens.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        for i in range(4):
            VA.mab(sl, 0.95 + i * 1.45, 2.25, 0, 1, 5, unit=0.90)
        textbox(sl, 0.95, 3.25, 5.80, 0.40, "4 groups of 15", size=18, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        mini_set_out(sl, 9.40, 2.05, ["", "1", "5"], ["", "", "4"], "×",
                     above={1: "2"}, answer=["", "6", "0"], scale=0.60)
        textbox(sl, 0.95, 4.00, 8.00, 1.90,
                ["Ones: 4 × 5 = 20 ones. That is 2 tens, 0 ones.",
                 "Write 0. Rename the 2 tens.",
                 "Tens: 4 × 1 ten = 4 tens. Add 2 tens: 6 tens."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "15 × 4 = 60", size=26, h=0.66)

    return reteach(
        prs, "Rename in Times",
        "Use blocks. 4 groups of 15. The ones make new tens.",
        draw,
        [
            "SAY:",
            "- 4 groups of 15. Each group is 1 ten and 5 ones.",
            "- The ones: 4 groups of 5 is 20 ones. That is 2 tens - swap them.",
            "- The tens: 4 tens, and the 2 new tens, make 6 tens. 60.",
            "",
            "DO:",
            "- Students build 4 groups of 15 with MAB and trade 20 ones for 2 rods.",
            "- Try next on boards: 14 x 3. Expect 42.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_array(sl, x, y, w, h):
    AL.array(sl, x + 0.05, y + 0.12, 3, 12, dot=0.11, gap=0.04, split=10,
             split_gap=0.10)
    textbox(sl, x, y + 0.55, 2.10, 1.10, ["3 rows of 12", "10 and 2"], size=12,
            bold=True, color=CHALK)
    textbox(sl, x + 2.02, y + 0.10, w - 2.02, h - 0.10,
            ["3 × 10 = 30", "3 × 2 = 6", "30 + 6 = 36"], size=13, bold=True,
            color=GREEN, space_after=3)


def _ex_extended(sl, x, y, w, h):
    VA.ext_set_out(sl, x + 0.30, y, 16, 4, scale=0.32, labels=False)
    textbox(sl, x + 1.70, y + 0.10, w - 1.70, h - 0.10,
            ["16 = 10 + 6", "6 × 4 = 24", "10 × 4 = 40", "24 + 40 = 64"], size=13,
            bold=True, color=CHALK, space_after=3)


def _ex_short(sl, x, y, w, h):
    mini_set_out(sl, x + 0.36, y, ["", "4", "7"], ["", "", "6"], "×",
                 above={1: "4"}, answer=["2", "8", "2"], scale=0.48)
    textbox(sl, x + 2.02, y + 0.10, w - 2.02, h - 0.10,
            ["7 × 6 = 42", "Write 2.", "Rename 4 tens.", "24 + 4 = 28 tens"],
            size=13, bold=True, color=CHALK, space_after=3)


PART = {"ex_h": 2.05, "q_size": 20, "a_size": 20, "a_dy": 0.0, "a_dx": 2.25}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, split into tens and ones.", "Next, multiply each part.",
                "Then, add the parts."],
         worked=_ex_array,
         questions=[("2 × 13", "= 26"), ("3 × 14", "= 42"), ("4 × 12", "= 48")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, partition the number.", "Next, ones row, then tens row.",
                "Then, add the two rows."],
         worked=_ex_extended,
         questions=[("13 × 5", "= 65"), ("18 × 3", "= 54"), ("24 × 4", "= 96")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, multiply the ones. Rename.", "Next, multiply the tens.",
                "Then, add the renamed tens."],
         worked=_ex_short,
         questions=[("26 × 3", "= 78"), ("35 × 4", "= 140"), ("68 × 7", "= 476")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Multiply", YOU_DO_PARTS,
        top_line="Work in your grid book. Start with Part 1. One digit in each square.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Part 1 uses an array. Part 2 writes both rows. Part 3 is the short",
            "  way with renaming.",
            "- Each part has its own example. Copy that set-out.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in either hinge.",
            "- Counters and grid paper on the tables for arrays.",
            "- Print the Enabling Scaffold for anyone who needs the arrays drawn.",
            "- Feedback names the step: You added the renamed tens after you",
            "  multiplied - that is why 35 x 4 is 140.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same order.",
            "Part 1: (a) 26  (b) 42  (c) 48.",
            "Part 2: (d) 65  (e) 54  (f) 96.",
            "Part 3: (g) 78  (h) 140  (i) 476.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (h) 35 x 4: the ones make 20, so 0 is written and 2 tens renamed.",
            "  Boards showing 120 forgot to add them.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    mini_set_out(sl, x + 0.62, y + 0.05, ["", "2", "5", "3"], ["", "", "", "4"],
                 "×", above={2: "1", 1: "2"}, answer=["1", "0", "1", "2"],
                 scale=0.60, headers=["Th", "H", "T", "O"])
    textbox(sl, x + 3.55, y + 0.10, w - 3.55, 2.40,
            ["Check by", "doubling:", "253 + 253", "= 506,", "506 + 506",
             "= 1012. Yes!"], size=15, bold=True, color=CHALK)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, multiply the ones. Rename.",
         "Next, tens, then hundreds. Add renamed.",
         "Then, check: double, then double again."],
        _ex_extension,
        [
            ("136 × 4. Then check by doubling twice.",
             "544  (136 doubled is 272, doubled again is 544)"),
            ("A school buys 6 boxes of 125 pencils. It gives out 480. How many are "
             "left?",
             "125 × 6 = 750.  750 - 480 = 270 pencils"),
            ("Is 48 × 7 = 286 reasonable? Estimate, then fix it.",
             "No. 50 × 7 = 350. It is 336."),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- These are 3-digit numbers times 1 digit. Same moves: ones first,",
            "  rename, add the renamed digit after you multiply.",
            "- Times 4 is double, then double again. Use it to check.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these problems on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 544. (k) 270 pencils - two steps, times then take",
            "away. (l) No - 336; 286 is far below the estimate of 350.",
            "Level 5 descriptor VC2M5N06: 253 x 4 by doubling is its own example.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (j), a 0 in the answer: 136 x 4 has none, but 253 x 4 does. Ask",
            "  students to say what each column made.",
        ],
        blurb="Level 5: bigger numbers",
        worked_heading="Worked example - 3 digits, then check",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Number: Multiply in Columns and Rename",
    header_notes=[
        "SAY:",
        "- We have added and subtracted in columns. Today we multiply.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 4, Session 3 of 4. The biggest step of the week: array, then",
        "area model, then the extended set-out, then the short set-out.",
        "Have counters, grid paper and MAB ready.",
        "",
        "PRIOR KNOWLEDGE: facts to 10 x 10 and 10 x a 1-digit number. If facts",
        "are slow, put a tables chart on the tables - the focus is the method.",
        "",
        "DECISION POINTS: Hinge 1 (partition), Hinge 2 (renamed tens), Exit Ticket.",
    ],
    review_focus="Rename and Regroup Numbers",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value: renaming numbers.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval, then a Do Now on Sessions 1 and 2. About 5 minutes;",
        "the Do Now is optional if time is short.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Split the Array",
    launch_materials="Counters or grid paper, one per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and some counters.",
        "",
        "DO:",
        "- Counters or grid paper on each table before the lesson.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 3)),
    intention="We are learning to multiply a 2-digit number by a 1-digit number "
              "in columns.",
    criteria=["use an array or groups to multiply, like 3 × 12.",
              "partition a number to multiply, like 16 × 4 = 40 + 24.",
              "multiply in columns and rename, like 47 × 6."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: with lots of equal groups, multiplying in columns is fast.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (arrays and partitioning, VC2M2N05), so",
        "it is in reach for everyone. The third is the short algorithm.",
    ],
    word_a="Product",
    word_b="Partition",
    mini_a=mini_product,
    mini_b=mini_partition,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_product,
    vocab_b=vocab_partition,
    explore_title="Multiply in Columns and Rename",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Practice sheet has the same questions as the first Your Turn",
        "  slide, with the set-outs drawn and room to work. Print it only if your",
        "  class needs paper. Click the link to open it.",
        "- Print the Enabling Scaffold before the lesson for students who need",
        "  the arrays drawn.",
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
    exit_questions=("39 × 4",
                    "Leo says 27 × 3 = 621. Find his mistake and fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Set out question 1 the short way. For question 2, find Leo's mistake.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 156. Leo wrote 2 x 3 = 6 and 7 x 3 = 21 side by side. The 2 is 2",
        "tens: 60 + 21 = 81.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who agree with Leo need the",
        "  partition re-teach before Session 4.",
        "",
        "SORT THE BOARDS for next session:",
        "- Both right: start Your Turn at Part 2.",
        "- Question 1 right only: Part 2 with the worked example, check in first.",
        "- Neither: Part 1 with the Enabling Scaffold and blocks; re-teach first.",
    ],
    reflect_criteria=["I can use an array or groups to multiply.",
                      "I can partition a number to multiply.",
                      "I can multiply in columns and rename."],
    reflect_question="Turn and talk: when do you add the renamed tens? How do you "
                     "know your answer makes sense?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: when do you add the renamed tens? How do",
        "  you know your answer makes sense?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: after multiplying the tens; and an estimate. Tomorrow",
        "students choose which of the three column moves a problem needs.",
    ],
)
