"""Week 6, Session 3 - The Written Addition Algorithm (Year 3/4)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from pptx.enum.shapes import MSO_SHAPE

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, add_shape, capture, icon, rename_flag,
    step_chip, textbox, vocab_card,
)
import _w6as_vis as V
from _w6as_common import built, hinge, reteach

SESSION = 3

FRAME_X, FRAME_Y = 1.90, 2.20
HEADS = ["H", "T", "O"]
STEP_X, TEXT_X, TEXT_W = 5.90, 7.40, 5.05


def step_row(sl, index, label, text, y):
    """Step chip on the left of the right-hand column, its instruction beside it."""
    return [step_chip(sl, STEP_X, y, label),
            textbox(sl, TEXT_X, y - 0.04, TEXT_W, 0.90, text, size=19, color=BLACK)]


# ======================================================================================
# Daily Review - near doubles
# ======================================================================================

def _double_rows(sl, a, b, x=1.85, y=2.70, cell=0.55, gap=0.07):
    """Two rows of cubes, `a` then `b`, with the extra cubes in a second colour."""
    step = cell + gap
    V.ones_blocks(sl, x, y, a, per_row=20, cell=cell, gap=gap)
    V.ones_blocks(sl, x, y + step, a, per_row=20, cell=cell, gap=gap)
    V.ones_blocks(sl, x + a * step, y + step, b - a, per_row=20, cell=cell, gap=gap,
                  fill=BLUE)
    textbox(sl, 0.95, y, 0.75, cell, str(a), size=30, bold=True, color=CHALK,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    textbox(sl, 0.95, y + step, 0.75, cell, str(b), size=30, bold=True, color=CHALK,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    return dict(step=step, cell=cell, y=y, double_w=a * step - gap,
                extra_x=x + a * step, extra_w=(b - a) * step - gap)


def dr_model(prs):
    def draw(sl):
        m = _double_rows(sl, 6, 7)
        return [
            capture(sl, lambda: (
                V.block_ring(sl, 1.85, m["y"], m["double_w"], m["step"] + m["cell"]),
                textbox(sl, 6.95, 2.70, 5.55, 0.80,
                        "Double 6 is 12. That double is hiding inside 6 + 7.",
                        size=22, color=BLACK),
            )),
            capture(sl, lambda: (
                V.block_ring(sl, m["extra_x"], m["y"] + m["step"], m["extra_w"],
                             m["cell"], color=BLUE),
                textbox(sl, 6.95, 3.75, 5.55, 0.80,
                        "7 is one more than 6, so add one more. 12 and 1 is 13.",
                        size=22, color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(sl, 2.60, 5.20, 8.10, "6 + 7 = 13",
                                                size=34, h=0.85)),
        ]

    return built(prs, "Daily Review: 6 + 7", "teacher", draw, [
        "SAY:",
        "- Daily Review first. Near doubles.",
        "- 6 and 7 are next-door numbers, so a double is hiding inside.",
        "- Double 6 is 12, then one more is 13.",
        "",
        "DO:",
        "- Point along the two rows of cubes as each ring appears.",
        "",
        "CLICK 1 - the double: 6 and 6 is 12.",
        "CLICK 2 - the extra one.",
        "CLICK 3 - the answer.",
        "",
        "TEACHER NOTES:",
        "Some of you may remember near doubles from earlier years. If this feels",
        "new, that is okay - we build it together.",
    ], prompt="6 and 7 are near doubles. Which double is hiding inside?")


def dr_turn(prs):
    def draw(sl):
        m = _double_rows(sl, 7, 8)
        return [
            capture(sl, lambda: (
                V.block_ring(sl, 1.85, m["y"], m["double_w"], m["step"] + m["cell"]),
                textbox(sl, 7.35, 2.70, 5.15, 0.80, "Double 7 is 14.", size=22,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                V.block_ring(sl, m["extra_x"], m["y"] + m["step"], m["extra_w"],
                             m["cell"], color=BLUE),
                textbox(sl, 7.35, 3.75, 5.15, 0.80, "Then one more: 14 and 1 is 15.",
                        size=22, color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(sl, 2.60, 5.20, 8.10, "7 + 8 = 15",
                                                size=34, h=0.85)),
        ]

    return built(prs, "Your turn: 7 + 8", "whiteboard", draw, [
        "SAY:",
        "- Your turn on whiteboards. 7 plus 8 with near doubles.",
        "- Find the double first, then adjust.",
        "",
        "DO:",
        "- 45 seconds, then chin it. Scan the room before you click.",
        "",
        "CLICK 1 - double 7 is 14.",
        "CLICK 2 - one more.",
        "CLICK 3 - the answer, 15.",
        "",
        "WATCH FOR:",
        "- Students who add one to the double twice and write 16.",
    ], prompt="Find the double, then adjust. Show me your thinking, not just 15.")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 547 divided by 4",
    icon_name="teacher",
    divisor="4",
    digits=["5", "4", "7"],
    quotient=["1", "3", "6"],
    steps=[
        dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="5 hundreds / 4 is 1 hundred, 1 hundred left over. Rename it "
                  "as 10 tens: the tens now hold 14."),
        dict(q=(1, "3"), rn=(2, "2"), flag="2 tens become 20 ones",
             text="14 tens / 4 is 3 tens, 2 tens left over. Rename them as "
                  "20 ones: the ones now hold 27."),
        dict(q=(2, "6"), rem=(3, "3"),
             text="27 ones / 4 is 6 ones, 3 ones left over. That 3 is the "
                  "remainder."),
    ],
    answer="547 divided by 4 = 136 r 3",
    check="Check: 4 x 136 = 544, and 544 + 3 = 547",
    note_lines=[
        "SAY:",
        "- Watch me. 547 shared into 4 equal groups, in the division bracket.",
        "- I work left to right, one place value column at a time.",
        "- When something is left over I RENAME it into the next column.",
        "",
        "DO:",
        "- Point to the H, T and O headers as you move across.",
        "",
        "CLICK 1 - hundreds: 1, with 1 hundred renamed as 10 tens.",
        "CLICK 2 - tens: 3, with 2 tens renamed as 20 ones.",
        "CLICK 3 - ones: 6, with 3 left over.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. The digit does not move - it changes unit.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 638 divided by 5",
    icon_name="whiteboard",
    divisor="5",
    digits=["6", "3", "8"],
    quotient=["1", "2", "7"],
    steps=[
        dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="6 hundreds / 5 is 1 hundred, 1 hundred left over. Rename it "
                  "as 10 tens: the tens now hold 13."),
        dict(q=(1, "2"), rn=(2, "3"), flag="3 tens become 30 ones",
             text="13 tens / 5 is 2 tens, 3 tens left over. Rename them as "
                  "30 ones: the ones now hold 38."),
        dict(q=(2, "7"), rem=(3, "3"),
             text="38 ones / 5 is 7 ones, with 3 ones left over."),
    ],
    answer="638 divided by 5 = 127 r 3",
    check="Check: 5 x 127 = 635, and 635 + 3 = 638",
    note_lines=[
        "SAY:",
        "- Your turn in your fluency book. 638 shared into 5 groups.",
        "- Set out the bracket first, then work column by column.",
        "",
        "DO:",
        "- 90 seconds. Walk the room and check the columns are lined up.",
        "",
        "CLICK 1 - hundreds, and the rename into the tens.",
        "CLICK 2 - tens, and the rename into the ones.",
        "CLICK 3 - ones, with the remainder.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Students who drop the leftover instead of renaming it. Ask them what",
        "  the 1 hundred is worth in the next column.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="4",
        digits=["8", "5", "2"],
        quotient=["2", "1", "3"],
        renames={2: "1"},
        answer="852 divided by 4 = 213",
        hints=["8 hundreds divided by 4 is 2 hundreds.",
               "5 tens divided by 4 is 1 ten, with 1 ten left over.",
               "Rename that 1 ten as 10 ones, so the ones column holds 12."],
    ),
    questions=[
        ("684 / 2", "342"),
        ("738 / 3", "246"),
        ("525 / 5", "105"),
        ("473 / 4", "118 r 1"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- Copy the set-out from the worked example on the left.",
        "",
        "DO:",
        "- 5 to 6 minutes. Circulate and check the H, T and O columns line up.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Question 3 has a zero in the answer. Question 4 finishes with a",
        "  remainder. Both need renaming, not dropping.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    CELL = 0.38
    GAP = 0.05

    def draw(sl):
        return [
            capture(sl, lambda: (
                V.ones_blocks(sl, 1.20, 3.00, 10, cell=CELL, gap=GAP),
                textbox(sl, 1.20, 2.50, 4.25, 0.42, "10 ones", size=21, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.block_ring(sl, 1.20, 3.00, 4.25, CELL, "group all 10 together"),
                V.trade_arrow(sl, 5.90, 3.06, 1.10, "becomes"),
            )),
            capture(sl, lambda: (
                V.ten_rod(sl, 7.40, 3.00, cell=CELL),
                textbox(sl, 7.40, 2.50, 3.80, 0.42, "1 ten", size=21, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER),
                textbox(sl, 7.40, 3.58, 3.80, 0.42, "same amount, new unit", size=16,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.rule_banner(sl, 1.20, 4.80, 10.90,
                              "Only one digit fits in a column. So 10 ones is "
                              "RENAMED as 1 ten."),
                textbox(sl, 1.20, 5.60, 10.90, 0.50,
                        "That rename is the whole trick behind the written method.",
                        size=20, color=CHALK, align=PP_ALIGN.CENTER),
            )),
        ]

    return built(prs, "What happens when a column makes ten or more?", "choral", draw,
                 [
                     "SAY:",
                     "- Here are ten ones. Count them with me.",
                     "- Ten ones is exactly the same amount as one ten.",
                     "- We cannot fit two digits in one column, so we rename.",
                     "- The amount does not change. Only the unit changes.",
                     "",
                     "DO:",
                     "- If you have MAB, trade 10 ones for 1 ten rod in front of them.",
                     "- Choral response: ten ones is the same as...? One ten.",
                     "",
                     "CLICK 1 - ten single ones.",
                     "CLICK 2 - group them.",
                     "CLICK 3 - the same amount as one ten.",
                     "CLICK 4 - the big idea for today.",
                     "",
                     "TEACHER NOTES:",
                     "Use the word rename from the very first minute. Do not say carry.",
                 ],
                 prompt="Ten ones will not fit in the ones column. What do we do?")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_algorithm(sl, cx, cy, cw, ch):
    scale = 0.60
    x = cx - (V.frame_w(HEADS, scale) + 0.70 * scale) / 2.0 + 0.70 * scale
    V.alg_set_out(sl, x, cy + 0.10, HEADS, ["3", "6", "7"], ["1", "5", "8"], "+",
                  above={1: "1", 0: "1"}, answer=["5", "2", "5"], scale=scale)
    textbox(sl, cx - 2.10, cy + 2.16, 4.20, 0.36, "the same steps every time",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_rename(sl, cx, cy, cw, ch):
    """Ten ones above, the rename arrow, one ten below - stacked so it can be big."""
    cell, gap = 0.30, 0.04
    cubes_w = V.ones_width(10, cell=cell, gap=gap)
    rod_w = cell * 10
    textbox(sl, cx - 2.10, cy + 0.12, 4.20, 0.34, "10 ones", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.ones_blocks(sl, cx - cubes_w / 2.0, cy + 0.50, 10, cell=cell, gap=gap)
    arrow = add_shape(sl, MSO_SHAPE.DOWN_ARROW, cx - 0.15, cy + 0.94, 0.30, 0.40)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = RED
    arrow.line.fill.background()
    textbox(sl, cx + 0.24, cy + 0.98, 1.60, 0.34, "rename", size=14, bold=True,
            color=RED)
    V.ten_rod(sl, cx - rod_w / 2.0, cy + 1.44, cell=cell)
    textbox(sl, cx - 2.10, cy + 1.82, 4.20, 0.34, "1 ten", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, cy + 2.18, 4.20, 0.34, "same amount, new unit", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words we need before we start.",
    "- An algorithm is a set method. Same steps, same order, every time.",
    "- To rename is to swap 10 of one unit for 1 of the next unit up.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Point to the diagram as you say the word so the picture sticks.",
]


def vocab_algorithm(prs):
    def example(sl, x, y):
        V.alg_set_out(sl, x + 0.95, y + 0.10, HEADS, ["3", "6", "7"], ["1", "5", "8"],
                      "+", above={1: "1", 0: "1"}, answer=["5", "2", "5"], scale=0.48)
        textbox(sl, x + 2.55, y + 0.22, 2.55, 1.60,
                "Same set-out every time:\n1. line up the columns\n2. start at the "
                "ones\n3. rename past 9", size=15, color=CHALK)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.10, y + 0.30, 5.10, 0.70, "367 + 158 = ?", size=34,
                bold=True, color=BLACK)
        textbox(sl, x + 0.10, y + 1.15, 5.10, 0.60, "7 + 8 is 15... 3 + 1 is 4...",
                size=20, color=RED)
        textbox(sl, x + 0.10, y + 1.80, 5.10, 0.40, "a different way every time",
                size=15, bold=True, color=RED)

    return vocab_card(
        prs, "Algorithm",
        "A set method we follow the same way, in the same order, every time.",
        ["The written algorithm:", "columns, then ones first."],
        ["Jumping around with no set-out.", "It is easy to lose a digit."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Algorithm. Say it with me.",
            "- An algorithm is a set method. Same steps, same order, every time.",
            "- The written algorithm always starts in the ones column.",
            "",
            "DO:",
            "- Read the three steps on the left together.",
            "",
            "WATCH FOR:",
            "- Students who start at the hundreds. The order is part of the method.",
        ])


def vocab_rename(prs):
    def example(sl, x, y):
        V.alg_set_out(sl, x + 0.90, y + 0.02, ["T", "O"], ["", "7"], ["", "8"], "+",
                      above={0: "1"}, answer=["", "5"], scale=0.55)
        textbox(sl, x + 2.60, y + 0.25, 3.20, 1.50,
                "7 + 8 = 15 ones.\nThat is 1 ten and 5 ones.\nWrite 5, and rename "
                "the ten\ninto the tens column.", size=16, color=CHALK)

    def nonexample(sl, x, y):
        V.alg_set_out(sl, x + 0.90, y + 0.02, ["T", "O"], ["", "7"], ["", "8"], "+",
                      answer=["", "15"], scale=0.55, answer_color=RED)
        textbox(sl, x + 2.60, y + 0.25, 3.20, 1.50,
                "15 will not fit in the ones\ncolumn. Only one digit lives\nin each "
                "column.", size=16, color=CHALK)

    return vocab_card(
        prs, "Rename",
        "Swapping 10 of one unit for 1 of the next unit up. The amount stays the same.",
        ["Write 5, rename 1 ten.", "10 ones became 1 ten."],
        ["Two digits crammed into", "one column."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Rename. Say it with me.",
            "- Renaming means swapping 10 ones for 1 ten. The amount is the same.",
            "- Some books call this carrying. We will say rename, because the ten",
            "  does not travel - it changes unit.",
            "",
            "DO:",
            "- Point to the small 1 above the tens column on the left.",
            "",
            "WATCH FOR:",
            "- Students who write the whole total under the ones column.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        V.alg_frame(sl, FRAME_X, FRAME_Y, HEADS, ["3", "6", "7"], ["1", "5", "8"], "+")
        return [
            capture(sl, lambda: step_row(
                sl, 1, "Step 1",
                "Line the columns up: hundreds under hundreds, tens under tens, "
                "ones under ones.", 2.25)),
            capture(sl, lambda: (
                V.alg_column_ring(sl, FRAME_X, FRAME_Y, 2),
                step_row(sl, 2, "Step 2",
                         "Always start in the ones. 7 ones and 8 ones is 15 ones.",
                         3.30),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 2, "5"),
                V.alg_above(sl, FRAME_X, FRAME_Y, 1, "1"),
                rename_flag(sl, 1.20, 5.75, "1 ten renamed into the tens", w=3.85),
                step_row(sl, 3, "Step 3",
                         "15 ones is 1 ten and 5 ones. Write 5 in the ones, and "
                         "rename the 1 ten into the tens column.", 4.35),
            )),
            capture(sl, lambda: V.rule_banner(
                sl, 5.90, 5.75, 6.55, "10 ones = 1 ten. One digit per column.")),
        ]

    return built(prs, "Watch me: line up, then start at the ones", "teacher", draw, [
        "SAY:",
        "- Watch me. 367 plus 158.",
        "- First I line the columns up. Hundreds, tens, ones.",
        "- I always start in the ones. 7 and 8 is 15 ones.",
        "- 15 ones is 1 ten and 5 ones. I write the 5 here, and I rename the ten.",
        "- The small 1 above the tens is that renamed ten.",
        "",
        "DO:",
        "- Model on the board as each step appears.",
        "",
        "CLICK 1 - the columns are lined up.",
        "CLICK 2 - the ones column, ringed.",
        "CLICK 3 - write 5, rename 1 ten.",
        "CLICK 4 - the rule behind the move.",
        "",
        "TEACHER NOTES:",
        "Say rename, not carry. The next slide finishes the tens and hundreds.",
    ], prompt="367 + 158. Line the columns up, then start in the ones.")


def i_do_2(prs):
    def draw(sl):
        V.alg_frame(sl, FRAME_X, FRAME_Y, HEADS, ["3", "6", "7"], ["1", "5", "8"], "+")
        V.alg_answer(sl, FRAME_X, FRAME_Y, 2, "5")
        V.alg_above(sl, FRAME_X, FRAME_Y, 1, "1")
        return [
            capture(sl, lambda: (
                V.alg_column_ring(sl, FRAME_X, FRAME_Y, 1),
                step_row(sl, 4, "Step 4",
                         "Tens next. The renamed 1 ten, 6 tens and 5 tens is 12 tens.",
                         2.25),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 1, "2"),
                V.alg_above(sl, FRAME_X, FRAME_Y, 0, "1"),
                rename_flag(sl, 1.20, 5.75, "1 hundred renamed into the hundreds",
                            w=3.85),
                step_row(sl, 5, "Step 5",
                         "12 tens is 1 hundred and 2 tens. Write 2, and rename the "
                         "1 hundred.", 3.20),
            )),
            capture(sl, lambda: (
                V.alg_column_ring(sl, FRAME_X, FRAME_Y, 0),
                V.alg_answer(sl, FRAME_X, FRAME_Y, 0, "5"),
                step_row(sl, 6, "Step 6",
                         "Hundreds: the renamed 1 hundred, 3 hundreds and 1 hundred "
                         "is 5 hundreds.", 4.15),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 5.90, 5.25, 6.55, "367 + 158 = 525", size=30),
                textbox(sl, 5.90, 6.10, 6.55, 0.45,
                        "Check: 525 - 158 = 367", size=18, color=CHALK,
                        align=PP_ALIGN.CENTER),
            )),
        ]

    return built(prs, "Watch me: finish the tens and hundreds", "teacher", draw, [
        "SAY:",
        "- The ones are done. Now the tens.",
        "- I must add the renamed ten as well: 1 and 6 and 5 is 12 tens.",
        "- 12 tens is 1 hundred and 2 tens, so I write 2 and rename the hundred.",
        "- Hundreds: 1 and 3 and 1 is 5 hundreds.",
        "- 367 plus 158 is 525.",
        "",
        "DO:",
        "- Tap the small renamed digit each time before you add the column.",
        "",
        "CLICK 1 - the tens column.",
        "CLICK 2 - write 2, rename 1 hundred.",
        "CLICK 3 - the hundreds column.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Students who forget to add the renamed digit. Point to it every column.",
    ], prompt="The ones are done. Now the tens - and do not forget the renamed ten.")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

HX, HY, HS = 2.00, 2.20, 0.85


def hinge_1(prs):
    def draw(sl):
        V.alg_frame(sl, HX, HY, HEADS, ["1", "5", "6"], ["1", "2", "7"], "+",
                    scale=HS)
        return [
            capture(sl, lambda: (
                V.alg_column_ring(sl, HX, HY, 2, scale=HS),
                textbox(sl, 5.60, 2.20, 6.90, 0.60,
                        "Ones first: 6 ones and 7 ones is 13 ones.", size=21,
                        bold=True, color=BLACK),
            )),
            capture(sl, lambda: (
                V.ones_blocks(sl, 5.70, 3.10, 13, per_row=20, cell=0.22, gap=0.03),
                V.block_ring(sl, 5.70, 3.10, V.ones_width(10, cell=0.22, gap=0.03),
                             0.22),
                V.trade_arrow(sl, 9.10, 3.14, 0.75, ""),
                V.ten_rod(sl, 10.05, 3.10, cell=0.22),
                textbox(sl, 5.60, 3.62, 6.90, 0.50,
                        "Group 10 of them into 1 ten. 3 ones are left over.",
                        size=19, color=BLACK),
                V.alg_answer(sl, HX, HY, 2, "3", scale=HS),
                V.alg_above(sl, HX, HY, 1, "1", scale=HS),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, HX, HY, 1, "8", scale=HS),
                V.alg_answer(sl, HX, HY, 0, "2", scale=HS),
                textbox(sl, 5.60, 4.20, 6.90, 0.45,
                        "Tens: 1 and 5 and 2 is 8. Hundreds: 1 and 1 is 2.",
                        size=19, color=BLACK),
                V.answer_banner(sl, 5.60, 4.75, 6.90, "156 + 127 = 283", size=28),
            )),
        ]

    return hinge(
        prs,
        "Set it out on your whiteboard: 156 + 127",
        "Columns first. Start at the ones. Rename if the column passes 9.",
        draw,
        "Writing 13 in the ones column",
        "Students add 6 and 7, get 13, and write the whole total under the ones. "
        "Only one digit lives in each column. Send them back to the blocks: 13 ones "
        "is 1 ten and 3 ones, so the 3 stays and the ten is renamed into the next "
        "column.",
        [
            "SAY:",
            "- Whiteboards. Set out 156 plus 127 in columns and solve it.",
            "- Start at the ones and rename if you need to.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - the ones column: 6 and 7 is 13.",
            "CLICK 2 - the blocks show 13 ones as 1 ten and 3 ones.",
            "CLICK 3 - the tens, the hundreds, and the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 283. Move to the We Do.",
            "PIVOT if boards show 2713 or a missing rename - use the optional",
            "re-teach slide that follows, then re-check with 138 + 145.",
        ])


def reteach_1(prs):
    CELL, GAP = 0.32, 0.04

    def draw(sl):
        cubes_w = V.ones_width(13, per_row=20, cell=CELL, gap=GAP)
        ten_w = V.ones_width(10, per_row=20, cell=CELL, gap=GAP)
        V.ones_blocks(sl, 1.10, 2.70, 13, per_row=20, cell=CELL, gap=GAP)
        V.block_ring(sl, 1.10, 2.70, ten_w, CELL, "group 10 ones")
        textbox(sl, 1.10, 2.20, cubes_w, 0.42, "13 ones", size=21, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

        V.trade_arrow(sl, 6.05, 2.76, 0.80, "rename")
        V.ten_rod(sl, 7.15, 2.70, cell=CELL)
        V.ones_blocks(sl, 10.55, 2.70, 3, cell=CELL, gap=GAP)
        textbox(sl, 7.15, 2.20, 4.40, 0.42, "1 ten and 3 ones", size=21, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

        V.alg_set_out(sl, 1.50, 3.85, ["T", "O"], ["", "6"], ["", "7"], "+",
                      above={0: "1"}, answer=["", "3"], scale=0.62)
        V.rule_banner(sl, 4.20, 4.30, 7.90,
                      "The 3 stays in the ones. The ten is renamed into the tens.")
        textbox(sl, 4.20, 5.15, 7.90, 0.50,
                "Nothing was lost. 13 ones and 1 ten + 3 ones are the same amount.",
                size=19, color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 6.35, 11.40, 0.45,
                "Re-check together: the ones column of 138 + 145.", size=21,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Why we rename",
                   "Build 13 ones, group ten of them, and watch the rename happen.",
                   draw, [
                       "SAY:",
                       "- Let us build it. Here are 13 ones.",
                       "- I group ten of them together. Ten ones is one ten.",
                       "- The ten goes into the tens column. Three ones stay behind.",
                       "- That move is the rename.",
                       "",
                       "DO:",
                       "- Do it with real MAB if you have it: 13 cubes, trade 10 for a rod.",
                       "- Re-check with the ones column of 138 + 145 before moving on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.alg_frame(sl, FRAME_X, FRAME_Y, HEADS, ["2", "8", "5"], ["1", "4", "7"], "+")
        return [
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 2, "2"),
                V.alg_above(sl, FRAME_X, FRAME_Y, 1, "1"),
                step_row(sl, 1, "Step 1",
                         "Ones: 5 and 7 is 12. Write 2, rename 1 ten.", 2.25),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 1, "3"),
                V.alg_above(sl, FRAME_X, FRAME_Y, 0, "1"),
                rename_flag(sl, 1.20, 5.75, "renamed twice in one sum", w=3.85),
                step_row(sl, 2, "Step 2",
                         "Tens: the renamed 1, plus 8 and 4, is 13 tens. Write 3, "
                         "rename 1 hundred.", 3.25),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 0, "4"),
                step_row(sl, 3, "Step 3",
                         "Hundreds: the renamed 1, plus 2 and 1, is 4 hundreds.",
                         4.35),
            )),
            capture(sl, lambda: V.answer_banner(sl, 5.90, 5.35, 6.55,
                                                "285 + 147 = 432", size=30)),
        ]

    return built(prs, "Together: 285 + 147", "whiteboard", draw, [
        "SAY:",
        "- Together now. 285 plus 147. Watch out - this one renames twice.",
        "- Ones first. 5 and 7 is 12. What do we write, and what do we rename?",
        "- Now the tens. Remember the renamed ten.",
        "- Then the hundreds.",
        "",
        "DO:",
        "- Take an answer from a pair before each click.",
        "- 2 minutes of partner talk before you reveal the total.",
        "",
        "CLICK 1 - the ones, and the first rename.",
        "CLICK 2 - the tens, and the second rename.",
        "CLICK 3 - the hundreds.",
        "CLICK 4 - the answer.",
        "",
        "WATCH FOR:",
        "- Pairs who rename once and stop. Ask them to read each column total aloud.",
    ], prompt="With your partner: this one renames TWICE. Ones, then tens, then "
              "hundreds.",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

WX, WY, WS = 1.60, 2.18, 0.72
CX2 = 9.90


def hinge_2(prs):
    def draw(sl):
        V.alg_set_out(sl, WX, WY, HEADS, ["3", "4", "8"], ["2", "1", "6"], "+",
                      answer=["5", "5", "4"], scale=WS, answer_color=RED)
        textbox(sl, 1.10, 4.72, 2.90, 0.40, "what they wrote", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                V.alg_column_ring(sl, WX, WY, 2, scale=WS),
                textbox(sl, 4.30, 2.18, 4.90, 0.80,
                        "Look at the ones. 8 ones and 6 ones is 14 ones - that is "
                        "more than 9.", size=20, bold=True, color=BLACK),
            )),
            capture(sl, lambda: (
                V.ones_blocks(sl, 4.30, 3.10, 14, per_row=20, cell=0.21, gap=0.03),
                V.block_ring(sl, 4.30, 3.10, V.ones_width(10, cell=0.21, gap=0.03),
                             0.21),
                textbox(sl, 4.30, 3.55, 4.90, 0.80,
                        "14 ones is 1 ten and 4 ones. They wrote the 4 but never "
                        "renamed the ten.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                V.alg_set_out(sl, CX2, WY, HEADS, ["3", "4", "8"], ["2", "1", "6"],
                              "+", above={1: "1"}, answer=["5", "6", "4"], scale=WS),
                textbox(sl, 9.40, 4.72, 2.90, 0.40, "renamed - correct", size=16,
                        bold=True, color=GREEN, align=PP_ALIGN.CENTER),
                V.answer_banner(sl, 4.30, 4.55, 4.90, "348 + 216 = 564", size=26),
            )),
        ]

    return hinge(
        prs,
        "Find the mistake: 348 + 216 = 554",
        "Check every column. Which one went wrong, and why?",
        draw,
        "Adding the columns but skipping the rename",
        "The ones column really does make 14, and the 4 is right. The error is the "
        "1 ten that was never renamed into the tens column, so the tens are one "
        "short. Students who add fast and write only the last digit make this every "
        "time. Fix it by asking, for every column: is it ten or more?",
        [
            "SAY:",
            "- A student worked out 348 plus 216 and got 554.",
            "- Turn and tell your partner which column went wrong.",
            "",
            "DO:",
            "- 60 seconds of partner talk, then take two answers before you click.",
            "",
            "CLICK 1 - ring the ones column.",
            "CLICK 2 - the blocks show 14 ones is 1 ten and 4 ones.",
            "CLICK 3 - the correct set-out beside it, and the right answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more say the rename was missed.",
            "PIVOT if the room cannot find it - use the optional re-teach slide that",
            "follows, then re-check with 367 + 125.",
        ],
        icon_name="turntalk")


def reteach_2(prs):
    def draw(sl):
        rows = [("1", "Add the whole column, including any renamed digit."),
                ("2", "Ask: is the total ten or more?"),
                ("3", "If yes - write the ones digit, and rename 1 into the next "
                      "column.")]
        for i, (num, text) in enumerate(rows):
            y = 2.30 + i * 1.00
            step_chip(sl, 0.95, y, "Step " + num)
            textbox(sl, 2.45, y - 0.04, 5.40, 0.90, text, size=20, color=BLACK)

        V.alg_set_out(sl, 9.10, 2.30, ["T", "O"], ["", "6"], ["", "8"], "+",
                      above={0: "1"}, answer=["", "4"], scale=0.62)
        textbox(sl, 8.20, 4.55, 4.10, 0.80,
                "The ones of 256 + 138:\n6 + 8 = 14. Write 4, rename 1 ten.",
                size=18, color=CHALK, align=PP_ALIGN.CENTER)

        V.rule_banner(sl, 0.95, 5.45, 7.00, "Every column, every time. Say it aloud.")
        textbox(sl, 0.95, 6.30, 11.40, 0.45,
                "Re-check together: say the routine for each column of 367 + 125.",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Say the rename routine",
                   "Three questions, said aloud, for every single column.",
                   draw, [
                       "SAY:",
                       "- Here is the routine. Say it with me for every column.",
                       "- Add the column. Is it ten or more? If yes, write the ones digit",
                       "  and rename one into the next column.",
                       "",
                       "DO:",
                       "- Chant the three steps twice as a class.",
                       "- Then walk the columns of 367 + 125 together, saying it each time.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.42, "Add: 367 + 158", size=21, bold=True,
            color=BLACK)
    V.alg_set_out(sl, x + 1.74, y + 0.46, HEADS, ["3", "6", "7"], ["1", "5", "8"],
                  "+", above={1: "1", 0: "1"}, answer=["5", "2", "5"], scale=0.58)
    textbox(sl, x + 0.25, y + 2.62, 4.45, 0.34,
            "Rename above the NEXT column.", size=16, bold=True, color=RED,
            align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.25, y + 3.02, 4.45, "367 + 158 = 525", size=22, h=0.58)


YOU_DO = dict(
    you_do_title="Your turn: the written addition algorithm",
    you_do_steps=["First: line up the columns.",
                  "Next: add from the ones.",
                  "Then: rename when a column passes 9."],
    you_do_columns=[
        ("mild", "Mild", ["47 + 38", "56 + 27", "65 + 18"],
         "Enabling Scaffold - the columns are drawn for you."),
        ("warm", "Warm", ["145 + 138", "367 + 256", "428 + 394"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["1246 + 3875", "Missing digits", "Why rename?"],
         "Extension - four-digit sums and puzzles."),
    ],
    you_do_callout="Rename, do not carry - 10 ones is 1 ten.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own sheet. Start on the colour I gave you.",
        "- Copy the set-out from the worked example on the left, including the",
        "  small renamed digit.",
        "",
        "DO:",
        "- Hand out the sheets. Circulate and check the columns are lined up.",
        "- Cold call two students to read one column total aloud.",
        "",
        "WATCH FOR:",
        "- Students who write the whole column total under the rule. Send them back",
        "  to the blocks on the re-teach slide.",
    ],
)


SESSION_3 = dict(
    session=SESSION,
    lesson_label="Lesson 3",
    topic="Number: The Written Addition Algorithm",
    header_notes=[
        "SAY:",
        "- Today we learn the written method for addition.",
        "- Columns, ones first, and renaming when a column gets too full.",
        "",
        "TEACHER NOTES:",
        "Week 6 Session 3. Some students may have seen this method before; if it is",
        "new, that is okay - we build it together today.",
        "Say rename, never carry, for the whole lesson.",
    ],
    review_focus="Near Doubles",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Near doubles.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk and low stakes.",
    ],
    reviews=[dr_model, dr_turn],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Ten Ones Make One Ten",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard. MAB blocks are optional.",
        "",
        "DO:",
        "- Have 13 ones cubes and a ten rod on the table if you have MAB.",
    ],
    launch=launch,
    intention="We are learning to add using the written algorithm, renaming when a "
              "column makes ten or more.",
    criteria=["I can line up the digits in the right place value columns.",
              "I can add each column, starting at the ones.",
              "I can rename 10 ones as 1 ten when a column passes 9."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone. The second is today's",
        "threshold. The third is the new move.",
    ],
    word_a="Algorithm",
    word_b="Rename",
    mini_a=mini_algorithm,
    mini_b=mini_rename,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_algorithm,
    vocab_b=vocab_rename,
    explore_title="The Written Addition Algorithm",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Both on your whiteboard. Set them out in columns and show your "
                "renaming.",
    exit_questions=("256 + 167", "374 + 248"),
    exit_blanks=["Answer: ____", "Show the small renamed digit above the column."],
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two sums. I want to see the columns and the renamed digits.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 256 + 167 = 423 (renames twice). 374 + 248 = 622 (renames twice).",
        "",
        "WATCH FOR:",
        "- Boards with no small renamed digit. Revisit the routine in Session 4.",
    ],
    reflect_criteria=["I can line up the digits in the right place value columns.",
                      "I can add each column, starting at the ones.",
                      "I can rename 10 ones as 1 ten when a column passes 9."],
    reflect_question="Turn and talk: what do we do when a column adds up to more "
                     "than 9?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner what we do when a column passes 9.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
    ],
    **YOU_DO
)
