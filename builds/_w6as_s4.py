"""Week 6, Session 4 - The Written Subtraction Algorithm (Year 3/4)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, add_shape, capture, icon, rename_flag,
    step_chip, textbox, vocab_card,
)
import _w6as_vis as V
from _w6as_common import built, hinge, reteach

SESSION = 4

FRAME_X, FRAME_Y = 1.90, 2.20
HEADS = ["H", "T", "O"]
STEP_X, TEXT_X, TEXT_W = 5.90, 7.40, 5.05


def step_row(sl, label, text, y):
    return [step_chip(sl, STEP_X, y, label),
            textbox(sl, TEXT_X, y - 0.04, TEXT_W, 0.90, text, size=19, color=BLACK)]


# ======================================================================================
# Daily Review - money: working out change
# ======================================================================================

BAR_X, BAR_Y, BAR_W, BAR_H = 3.30, 2.90, 7.60, 0.72


def _change_review(prs, title, icon_name, cost, prompt, note_lines):
    change = 100 - cost

    def draw(sl):
        return [
            capture(sl, lambda: (
                V.whole_bar(sl, BAR_X, BAR_Y, BAR_W, "100c", h=BAR_H,
                            label="you pay"),
                textbox(sl, 0.95, 2.20, 11.40, 0.45,
                        "$1 is the whole. The cost and the change are the two parts.",
                        size=20, color=BLACK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: V.part_bars(
                sl, BAR_X, BAR_Y + BAR_H + 0.18, BAR_W, cost, change,
                h=BAR_H, b_text="?", a_label="the cost", b_label="the change")),
            capture(sl, lambda: (
                V.part_bars(sl, BAR_X, BAR_Y + BAR_H + 0.18, BAR_W, cost, change,
                            h=BAR_H, a_label="the cost", b_label="the change"),
                V.answer_banner(sl, 2.60, 5.20, 8.10,
                                "100 - %d = %d,  so the change is %dc"
                                % (cost, change, change), size=30, h=0.85),
            )),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def dr_model(prs):
    return _change_review(prs, "Daily Review: change from $1", "teacher", 65,
                          "A drink costs 65c. You pay with $1. What is your change?",
                          [
                              "SAY:",
                              "- Daily Review. Working out change.",
                              "- Change is a subtraction. The dollar is the whole.",
                              "- One part is the cost. The other part is the change.",
                              "- 100 take away 65 leaves 35 cents.",
                              "",
                              "DO:",
                              "- Point to the whole bar, then to each part.",
                              "",
                              "CLICK 1 - the whole: 100 cents.",
                              "CLICK 2 - the cost, and the missing part.",
                              "CLICK 3 - the change, and the number sentence.",
                              "",
                              "TEACHER NOTES:",
                              "$1 = 100c. Keep everything in cents so the subtraction is clean.",
                          ])


def dr_turn(prs):
    return _change_review(prs, "Your turn: change from $1", "whiteboard", 80,
                          "A snack costs 80c. You pay with $1. What is your change?",
                          [
                              "SAY:",
                              "- Your turn on whiteboards. A snack costs 80 cents.",
                              "- You pay with a dollar. How much change?",
                              "",
                              "DO:",
                              "- 45 seconds, then chin it. Scan before you click.",
                              "",
                              "CLICK 1 - the whole: 100 cents.",
                              "CLICK 2 - the cost, and the missing part.",
                              "CLICK 3 - the change, 20 cents.",
                              "",
                              "WATCH FOR:",
                              "- Students who work in dollars and cents at the same time.",
                              "  Convert the dollar to 100c first.",
                          ])


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 736 divided by 5",
    icon_name="teacher",
    divisor="5",
    digits=["7", "3", "6"],
    quotient=["1", "4", "7"],
    steps=[
        dict(q=(0, "1"), rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="7 hundreds / 5 is 1 hundred, 2 hundreds left over. Rename them "
                  "as 20 tens: the tens now hold 23."),
        dict(q=(1, "4"), rn=(2, "3"), flag="3 tens become 30 ones",
             text="23 tens / 5 is 4 tens, 3 tens left over. Rename them as 30 ones: "
                  "the ones now hold 36."),
        dict(q=(2, "7"), rem=(3, "1"),
             text="36 ones / 5 is 7 ones, 1 one left over. That 1 is the "
                  "remainder."),
    ],
    answer="736 divided by 5 = 147 r 1",
    check="Check: 5 x 147 = 735, and 735 + 1 = 736",
    note_lines=[
        "SAY:",
        "- Watch me. 736 shared into 5 equal groups.",
        "- Same routine as yesterday: divide the column, rename what is left over.",
        "",
        "DO:",
        "- Point to the H, T and O headers as you move across.",
        "",
        "CLICK 1 - hundreds: 1, with 2 hundreds renamed as 20 tens.",
        "CLICK 2 - tens: 4, with 3 tens renamed as 30 ones.",
        "CLICK 3 - ones: 7, with 1 left over.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. The leftover changes unit, it does not move.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 419 divided by 3",
    icon_name="whiteboard",
    divisor="3",
    digits=["4", "1", "9"],
    quotient=["1", "3", "9"],
    steps=[
        dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="4 hundreds / 3 is 1 hundred, 1 hundred left over. Rename it as "
                  "10 tens: the tens now hold 11."),
        dict(q=(1, "3"), rn=(2, "2"), flag="2 tens become 20 ones",
             text="11 tens / 3 is 3 tens, 2 tens left over. Rename them as 20 ones: "
                  "the ones now hold 29."),
        dict(q=(2, "9"), rem=(3, "2"),
             text="29 ones / 3 is 9 ones, with 2 ones left over."),
    ],
    answer="419 divided by 3 = 139 r 2",
    check="Check: 3 x 139 = 417, and 417 + 2 = 419",
    note_lines=[
        "SAY:",
        "- Your turn in your fluency book. 419 shared into 3 groups.",
        "- Bracket first, then work left to right.",
        "",
        "DO:",
        "- 90 seconds. Walk the room and check the columns line up.",
        "",
        "CLICK 1 - hundreds, and the rename into the tens.",
        "CLICK 2 - tens, and the rename into the ones.",
        "CLICK 3 - ones, with the remainder.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Students who write 13 r 9. That means the middle column was skipped.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="4",
        digits=["9", "3", "6"],
        quotient=["2", "3", "4"],
        renames={1: "1", 2: "1"},
        answer="936 divided by 4 = 234",
        hints=["9 hundreds / 4 is 2 hundreds, 1 hundred left over.",
               "Rename it as 10 tens, so the tens hold 13. 13 / 4 is 3, 1 ten left.",
               "Rename that 1 ten as 10 ones, so the ones hold 16. 16 / 4 is 4."],
    ),
    questions=[
        ("848 / 4", "212"),
        ("952 / 7", "136"),
        ("618 / 6", "103"),
        ("725 / 6", "120 r 5"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- Copy the set-out from the worked example on the left.",
        "",
        "DO:",
        "- 5 to 6 minutes. Circulate and check for the small renamed digits.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Questions 3 and 4 have a zero in the answer. Students often leave it out",
        "  and end up with a two-digit answer.",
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
                V.ten_rod(sl, 1.20, 3.00, cell=CELL),
                textbox(sl, 1.20, 2.50, 3.80, 0.42, "1 ten", size=21, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.block_ring(sl, 1.20, 3.00, CELL * 10, CELL, "break it open"),
                V.trade_arrow(sl, 5.45, 3.06, 1.10, "becomes"),
            )),
            capture(sl, lambda: (
                V.ones_blocks(sl, 7.00, 3.00, 10, cell=CELL, gap=GAP),
                textbox(sl, 7.00, 2.50, 4.25, 0.42, "10 ones", size=21, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER),
                textbox(sl, 7.00, 3.58, 4.25, 0.42, "same amount, new unit", size=16,
                        bold=True, color=BLUE, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: (
                V.rule_banner(sl, 1.20, 4.80, 10.90,
                              "Not enough ones? RENAME 1 ten as 10 ones. Now there "
                              "are enough."),
                textbox(sl, 1.20, 5.60, 10.90, 0.50,
                        "Yesterday we renamed upwards. Today we rename the other way.",
                        size=20, color=CHALK, align=PP_ALIGN.CENTER),
            )),
        ]

    return built(prs, "What if there are not enough ones?", "choral", draw, [
        "SAY:",
        "- Here is one ten.",
        "- If I cannot take enough ones away, I break the ten open.",
        "- One ten is exactly the same amount as ten ones.",
        "- Nothing is lost. Only the unit changes.",
        "",
        "DO:",
        "- If you have MAB, swap 1 ten rod for 10 ones cubes in front of them.",
        "- Choral response: one ten is the same as...? Ten ones.",
        "",
        "CLICK 1 - one ten.",
        "CLICK 2 - break it open.",
        "CLICK 3 - the same amount as ten ones.",
        "CLICK 4 - the big idea for today.",
        "",
        "TEACHER NOTES:",
        "Some classes call this trading or borrowing. We say rename all week, so",
        "addition and subtraction use one word.",
    ], prompt="4 ones, take away 8 ones. There are not enough. Where do we get more?")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_column(sl, cx, cy, cw, ch):
    scale = 0.60
    x = cx - (V.frame_w(HEADS, scale) + 0.70 * scale) / 2.0 + 0.70 * scale
    V.alg_set_out(sl, x, cy + 0.10, HEADS, ["3", "6", "4"], ["1", "2", "8"], "-",
                  above={1: "5", 2: "14"}, strikes=(1,), answer=["2", "3", "6"],
                  scale=scale)
    V.alg_column_ring(sl, x, cy + 0.10, 2, scale=scale)
    textbox(sl, cx - 2.10, cy + 2.16, 4.20, 0.36, "one lane for each place value",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_difference(sl, cx, cy, cw, ch):
    w = 3.80
    V.whole_bar(sl, cx - w / 2.0, cy + 0.32, w, "364", h=0.52, size=20)
    V.part_bars(sl, cx - w / 2.0, cy + 1.00, w, 128, 236, h=0.52, size=20,
                a_label="taken away", b_label="the difference")
    textbox(sl, cx - 2.10, cy + 2.06, 4.20, 0.36, "364 - 128 = 236", size=17,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words we need before we start.",
    "- A column is a place value lane. Ones, tens and hundreds each get their own.",
    "- The difference is the answer to a subtraction - how far apart two numbers are.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Point to the ringed lane, then to the shorter bar, as you say each word.",
]


def vocab_column(prs):
    def example(sl, x, y):
        V.alg_set_out(sl, x + 0.95, y + 0.10, HEADS, ["3", "6", "4"], ["1", "2", "8"],
                      "-", above={1: "5", 2: "14"}, strikes=(1,),
                      answer=["2", "3", "6"], scale=0.48)
        textbox(sl, x + 2.45, y + 0.22, 2.65, 1.60,
                "Every digit sits in its own lane. Ones under ones, tens under "
                "tens, hundreds under hundreds.", size=15, color=CHALK)

    def nonexample(sl, x, y):
        V.alg_set_out(sl, x + 0.95, y + 0.10, HEADS, ["3", "6", "4"], ["2", "8", ""],
                      "-", scale=0.48)
        textbox(sl, x + 2.45, y + 0.22, 2.65, 1.60,
                "28 written in the wrong lanes. The 8 is sitting in the tens, so "
                "the answer will be wildly wrong.", size=15, color=CHALK)

    return vocab_card(
        prs, "Column",
        "A place value lane. Ones, tens and hundreds each have their own column.",
        ["Ones under ones.", "Tens under tens."],
        ["28 pushed to the left.", "The digits are in the wrong lanes."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Column. Say it with me.",
            "- A column is a place value lane. Each lane holds one unit.",
            "- Lining the columns up is the first thing we do, every single time.",
            "",
            "DO:",
            "- Point down each lane on the left and name it: ones, tens, hundreds.",
            "",
            "WATCH FOR:",
            "- Students who line numbers up on the left instead of the right.",
        ])


def vocab_difference(prs):
    def example(sl, x, y):
        V.whole_bar(sl, x + 0.35, y + 0.20, 4.60, "364", h=0.55, size=22)
        V.part_bars(sl, x + 0.35, y + 0.95, 4.60, 128, 236, h=0.55, size=22,
                    a_label="taken away", b_label="the difference")
        textbox(sl, x + 0.35, y + 1.78, 4.60, 0.36, "364 - 128 = 236", size=20,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.10, y + 0.35, 5.10, 0.70, "364 - 128 = 492", size=32,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.10, y + 1.20, 5.10, 0.90,
                "492 is bigger than 364. A difference can never be larger than the "
                "number you started with.", size=17, color=CHALK,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Difference",
        "The answer to a subtraction. It is how far apart the two numbers are.",
        ["364 take away 128", "leaves a difference of 236."],
        ["That is the total, not", "the difference."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Difference. Say it with me.",
            "- The difference is the answer to a subtraction.",
            "- It is the gap between the two numbers - how far apart they are.",
            "- A difference is always smaller than the number you started with.",
            "",
            "DO:",
            "- Run a finger along the shorter blue bar and name it the difference.",
            "",
            "WATCH FOR:",
            "- Students who add when they see the word difference.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        V.alg_frame(sl, FRAME_X, FRAME_Y, HEADS, ["3", "6", "4"], ["1", "2", "8"], "-")
        return [
            capture(sl, lambda: step_row(
                sl, "Step 1",
                "Line the columns up and start in the ones, just like addition.",
                2.15)),
            capture(sl, lambda: (
                V.alg_column_ring(sl, FRAME_X, FRAME_Y, 2),
                step_row(sl, "Step 2",
                         "Ones: 4 take away 8. There are not enough ones.", 3.10),
            )),
            capture(sl, lambda: (
                V.alg_strike(sl, FRAME_X, FRAME_Y, 1),
                V.alg_above(sl, FRAME_X, FRAME_Y, 1, "5"),
                V.alg_above(sl, FRAME_X, FRAME_Y, 2, "14"),
                rename_flag(sl, 1.20, 5.75, "1 ten renamed as 10 ones", w=3.85),
                step_row(sl, "Step 3",
                         "Rename 1 ten as 10 ones. 6 tens becomes 5 tens, ones "
                         "become 14.", 4.05),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 2, "6"),
                step_row(sl, "Step 4", "Now the ones work: 14 take away 8 is 6.",
                         5.00),
            )),
        ]

    return built(prs, "Watch me: not enough ones, so rename", "teacher", draw, [
        "SAY:",
        "- Watch me. 364 take away 128.",
        "- Columns lined up, and I start in the ones, same as addition.",
        "- Ones: I need 4 take away 8. I do not have enough ones.",
        "- So I rename one ten. The 6 tens becomes 5 tens, and the ones become 14.",
        "- Now 14 take away 8 is 6.",
        "",
        "DO:",
        "- Cross out the 6, write 5 above it, write 14 above the ones.",
        "",
        "CLICK 1 - the columns are lined up.",
        "CLICK 2 - the ones column: not enough.",
        "CLICK 3 - rename 1 ten as 10 ones.",
        "CLICK 4 - now the ones work.",
        "",
        "TEACHER NOTES:",
        "Say rename, not borrow. Nothing is borrowed - the ten changes unit.",
        "The next slide finishes the tens and hundreds.",
    ], prompt="364 - 128. Start in the ones - but there are not enough ones.")


def i_do_2(prs):
    def draw(sl):
        V.alg_frame(sl, FRAME_X, FRAME_Y, HEADS, ["3", "6", "4"], ["1", "2", "8"], "-")
        V.alg_strike(sl, FRAME_X, FRAME_Y, 1)
        V.alg_above(sl, FRAME_X, FRAME_Y, 1, "5")
        V.alg_above(sl, FRAME_X, FRAME_Y, 2, "14")
        V.alg_answer(sl, FRAME_X, FRAME_Y, 2, "6")
        return [
            capture(sl, lambda: (
                V.alg_column_ring(sl, FRAME_X, FRAME_Y, 1),
                V.alg_answer(sl, FRAME_X, FRAME_Y, 1, "3"),
                step_row(sl, "Step 5",
                         "Tens: use the renamed 5, not the 6. 5 - 2 = 3 tens.",
                         2.20),
            )),
            capture(sl, lambda: (
                V.alg_column_ring(sl, FRAME_X, FRAME_Y, 0),
                V.alg_answer(sl, FRAME_X, FRAME_Y, 0, "2"),
                step_row(sl, "Step 6",
                         "Hundreds: 3 hundreds take away 1 hundred is 2 hundreds.",
                         3.20),
            )),
            capture(sl, lambda: V.answer_banner(sl, 5.90, 4.35, 6.55,
                                                "364 - 128 = 236", size=30)),
            capture(sl, lambda: V.check_row(
                sl, 5.90, 5.35, 6.55, "Check: 236 + 128 = 364", ok=True)),
        ]

    return built(prs, "Watch me: finish, then check by adding back", "teacher", draw, [
        "SAY:",
        "- The ones are done. Now the tens.",
        "- Careful: the tens are 5 now, not 6. I renamed one of them.",
        "- 5 tens take away 2 tens is 3 tens. Hundreds: 3 take away 1 is 2.",
        "- 364 take away 128 is 236.",
        "- Now I check by adding my answer back on: 236 plus 128 is 364.",
        "",
        "DO:",
        "- Tap the crossed-out 6 and the renamed 5 before adding the tens.",
        "",
        "CLICK 1 - the tens, using the renamed 5.",
        "CLICK 2 - the hundreds.",
        "CLICK 3 - the answer.",
        "CLICK 4 - the check by adding back.",
        "",
        "WATCH FOR:",
        "- Students who use the crossed-out 6. Point at the strike every time.",
    ], prompt="The ones are done. Use the RENAMED tens digit, not the crossed-out one.")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

HX, HY, HS = 2.00, 2.20, 0.82


def hinge_1(prs):
    CELL, GAP = 0.19, 0.03

    def draw(sl):
        V.alg_frame(sl, HX, HY, HEADS, ["2", "4", "3"], ["1", "1", "7"], "-",
                    scale=HS)
        return [
            capture(sl, lambda: (
                V.alg_column_ring(sl, HX, HY, 2, scale=HS),
                textbox(sl, 5.60, 2.20, 6.90, 0.60,
                        "Ones: 3 take away 7. There are not enough ones.", size=21,
                        bold=True, color=BLACK),
            )),
            capture(sl, lambda: (
                V.ten_rod(sl, 5.60, 3.05, cell=CELL),
                V.ones_blocks(sl, 7.65, 3.05, 3, cell=CELL, gap=GAP),
                V.trade_arrow(sl, 8.55, 3.09, 0.60, ""),
                V.ones_blocks(sl, 9.40, 3.05, 13, per_row=20, cell=CELL, gap=GAP),
                textbox(sl, 5.60, 3.45, 6.90, 0.50,
                        "Rename 1 ten as 10 ones. 3 ones become 13 ones.", size=19,
                        color=BLACK),
                V.alg_strike(sl, HX, HY, 1, scale=HS),
                V.alg_above(sl, HX, HY, 1, "3", scale=HS),
                V.alg_above(sl, HX, HY, 2, "13", scale=HS),
                V.alg_answer(sl, HX, HY, 2, "6", scale=HS),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, HX, HY, 1, "2", scale=HS),
                V.alg_answer(sl, HX, HY, 0, "1", scale=HS),
                textbox(sl, 5.60, 4.10, 6.90, 0.45,
                        "Tens: 3 take away 1 is 2. Hundreds: 2 take away 1 is 1.",
                        size=19, color=BLACK),
                V.answer_banner(sl, 5.60, 4.70, 6.90, "243 - 117 = 126", size=28),
            )),
        ]

    return hinge(
        prs,
        "Set it out on your whiteboard: 243 - 117",
        "Columns first. Start at the ones. Rename if you cannot take away.",
        draw,
        "Flipping the column to do 7 - 3 instead of renaming",
        "The ones column asks for 3 take away 7, so students quietly swap it to "
        "7 take away 3 and write 4. Subtraction is not commutative - the top number "
        "is the amount you have. Send them back to the blocks: you cannot take 7 "
        "from 3 until a ten is renamed.",
        [
            "SAY:",
            "- Whiteboards. Set out 243 take away 117 in columns and solve it.",
            "- Start at the ones, and rename if you cannot take away.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - the ones column: not enough.",
            "CLICK 2 - the blocks show 1 ten renamed as 10 ones, so ones become 13.",
            "CLICK 3 - the tens, the hundreds, and the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 126. Move to the We Do.",
            "PIVOT if boards show 134 - that is the flip error - use the optional",
            "re-teach slide that follows, then re-check with 252 - 137.",
        ])


def reteach_1(prs):
    CELL, GAP = 0.32, 0.04

    def draw(sl):
        rod_w = CELL * 10
        four_w = V.ones_width(4, cell=CELL, gap=GAP)
        V.ten_rod(sl, 1.10, 2.70, cell=CELL)
        V.ones_blocks(sl, 1.10 + rod_w + 0.22, 2.70, 4, cell=CELL, gap=GAP)
        textbox(sl, 1.10, 2.20, rod_w + 0.22 + four_w, 0.42, "1 ten and 4 ones",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.block_ring(sl, 1.10, 2.70, rod_w, CELL, "break the ten open")

        V.trade_arrow(sl, 6.20, 2.76, 0.80, "rename")
        V.ones_blocks(sl, 7.30, 2.70, 14, per_row=20, cell=CELL, gap=GAP)
        textbox(sl, 7.30, 2.20, V.ones_width(14, per_row=20, cell=CELL, gap=GAP),
                0.42, "14 ones", size=21, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)

        V.alg_set_out(sl, 1.50, 3.85, ["T", "O"], ["6", "4"], ["2", "8"], "-",
                      above={0: "5", 1: "14"}, strikes=(0,), answer=["3", "6"],
                      scale=0.62)
        V.rule_banner(sl, 4.60, 4.30, 7.50,
                      "Now there are enough ones: 14 take away 8 is 6.")
        textbox(sl, 4.60, 5.15, 7.50, 0.50,
                "Nothing was lost. 1 ten and 4 ones is the same as 14 ones.",
                size=19, color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 6.35, 11.40, 0.45,
                "Re-check together: the ones column of 252 - 137.", size=21,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Why we rename",
                   "Break one ten open and watch the ones column fill up.",
                   draw, [
                       "SAY:",
                       "- We have 1 ten and 4 ones, and we need to take 8 ones away.",
                       "- Four is not enough, so I break the ten open.",
                       "- Ten ones plus the four we had is fourteen ones.",
                       "- Now I can take 8 away. That is the rename.",
                       "",
                       "DO:",
                       "- Do it with real MAB if you have it: swap 1 rod for 10 cubes.",
                       "- Re-check with the ones column of 252 - 137 before moving on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.alg_frame(sl, FRAME_X, FRAME_Y, HEADS, ["4", "5", "2"], ["1", "8", "7"], "-")
        return [
            capture(sl, lambda: (
                V.alg_strike(sl, FRAME_X, FRAME_Y, 1),
                V.alg_above(sl, FRAME_X, FRAME_Y, 1, "4"),
                V.alg_above(sl, FRAME_X, FRAME_Y, 2, "12"),
                V.alg_answer(sl, FRAME_X, FRAME_Y, 2, "5"),
                step_row(sl, "Step 1",
                         "Ones: 2 take away 7 will not work. Rename 1 ten: 12 "
                         "take away 7 is 5.", 2.20),
            )),
            capture(sl, lambda: (
                V.alg_strike(sl, FRAME_X, FRAME_Y, 0),
                V.alg_above(sl, FRAME_X, FRAME_Y, 0, "3"),
                V.alg_above_strike(sl, FRAME_X, FRAME_Y, 1),
                V.alg_above(sl, FRAME_X, FRAME_Y, 1, "14", level=1),
                rename_flag(sl, 1.20, 5.75, "renamed twice in one subtraction",
                            w=3.85),
                step_row(sl, "Step 2",
                         "Tens: 4 take away 8 will not work either. Rename "
                         "1 hundred: the tens become 14.", 3.20),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 1, "6"),
                step_row(sl, "Step 3", "14 tens take away 8 tens is 6 tens.", 4.20),
            )),
            capture(sl, lambda: (
                V.alg_answer(sl, FRAME_X, FRAME_Y, 0, "2"),
                V.answer_banner(sl, 5.90, 5.15, 6.55, "452 - 187 = 265", size=30),
            )),
        ]

    return built(prs, "Together: 452 - 187", "whiteboard", draw, [
        "SAY:",
        "- Together now. 452 take away 187. This one renames twice.",
        "- Ones first. 2 take away 7? No. So we rename a ten.",
        "- Now the tens. We only have 4 tens left, and we need to take 8.",
        "- So we rename a hundred: the tens become 14.",
        "- Then the hundreds: 3 take away 1 is 2.",
        "",
        "DO:",
        "- Take an answer from a pair before each click.",
        "- 2 minutes of partner talk before you reveal the total.",
        "",
        "CLICK 1 - the first rename, and the ones.",
        "CLICK 2 - the second rename: the 4 is crossed out and becomes 14.",
        "CLICK 3 - the tens.",
        "CLICK 4 - the hundreds and the answer.",
        "",
        "WATCH FOR:",
        "- Pairs who forget the tens digit is now 4, not 5. Point at the strike.",
    ], prompt="With your partner: this one renames TWICE. Watch the tens carefully.",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

WX, WY, WS = 1.60, 2.18, 0.68
CX2 = 9.90


def hinge_2(prs):
    def draw(sl):
        V.alg_set_out(sl, WX, WY, HEADS, ["5", "6", "3"], ["2", "4", "7"], "-",
                      answer=["3", "2", "4"], scale=WS, answer_color=RED)
        textbox(sl, 1.10, 4.70, 2.90, 0.40, "what they wrote", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                V.alg_column_ring(sl, WX, WY, 2, scale=WS),
                textbox(sl, 4.30, 2.18, 4.90, 0.66,
                        "They wrote 4 in the ones. But 3 take away 7 is not 4.",
                        size=20, bold=True, color=BLACK),
            )),
            capture(sl, lambda: (
                V.ones_blocks(sl, 4.30, 3.05, 3, cell=0.24, gap=0.04),
                textbox(sl, 5.30, 3.00, 3.90, 0.40, "only 3 ones to take from",
                        size=17, bold=True, color=RED),
                textbox(sl, 4.30, 3.55, 4.90, 0.70,
                        "You cannot take 7 from 3. Rename a ten first.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                V.alg_set_out(sl, CX2, WY, HEADS, ["5", "6", "3"], ["2", "4", "7"],
                              "-", above={1: "5", 2: "13"}, strikes=(1,),
                              answer=["3", "1", "6"], scale=WS),
                textbox(sl, 9.40, 4.70, 2.90, 0.40, "renamed - correct", size=16,
                        bold=True, color=GREEN, align=PP_ALIGN.CENTER),
                V.answer_banner(sl, 4.30, 4.55, 4.90, "563 - 247 = 316", size=26, h=0.62),
            )),
        ]

    return hinge(
        prs,
        "Find the mistake: 563 - 247 = 324",
        "Check every column. Which one went wrong, and why?",
        draw,
        "Always doing big digit take small digit",
        "In addition the order inside a column does not matter, so students carry "
        "that habit into subtraction and flip 3 - 7 into 7 - 3. The top number is "
        "what you have; the bottom number is what you remove. If the top is smaller, "
        "rename first. Ask: what have I got, and what am I taking away?",
        [
            "SAY:",
            "- A student worked out 563 take away 247 and got 324.",
            "- Turn and tell your partner which column went wrong.",
            "",
            "DO:",
            "- 60 seconds of partner talk, then take two answers before you click.",
            "",
            "CLICK 1 - ring the ones column: they flipped it.",
            "CLICK 2 - only 3 ones are there to take from.",
            "CLICK 3 - the correct set-out beside it, and the right answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more say the ones were flipped.",
            "PIVOT if the room cannot find it - use the optional re-teach slide that",
            "follows, then re-check with 534 - 286.",
        ],
        icon_name="turntalk")


def reteach_2(prs):
    def draw(sl):
        rows = [("1", "Ask: can I take the bottom digit from the top digit?"),
                ("2", "If yes - subtract, and move to the next column."),
                ("3", "If no - rename 1 from the next column first, then subtract.")]
        for i, (num, text) in enumerate(rows):
            y = 2.30 + i * 1.00
            step_chip(sl, 0.95, y, "Step " + num)
            textbox(sl, 2.45, y - 0.04, 5.40, 0.90, text, size=20, color=BLACK)

        V.alg_set_out(sl, 9.10, 2.30, ["T", "O"], ["2", "6"], ["1", "8"], "-",
                      above={0: "1", 1: "16"}, strikes=(0,), answer=["", "8"],
                      scale=0.62)
        textbox(sl, 8.20, 4.55, 4.10, 0.80,
                "The ones of 426 - 218:\n6 - 8 will not work, so rename. 16 - 8 = 8.",
                size=18, color=CHALK, align=PP_ALIGN.CENTER)

        V.rule_banner(sl, 0.95, 5.45, 7.00, "Ask the question before every column.")
        textbox(sl, 0.95, 6.30, 11.40, 0.45,
                "Re-check together: say the routine for each column of 534 - 286.",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Say the rename routine",
                   "One question, asked aloud, before every single column.",
                   draw, [
                       "SAY:",
                       "- Here is the routine. Say it with me before every column.",
                       "- Can I take the bottom from the top? If yes, subtract.",
                       "- If no, rename one from the next column first.",
                       "",
                       "DO:",
                       "- Chant the three steps twice as a class.",
                       "- Then walk the columns of 534 - 286 together, asking each time.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.42, "Subtract: 364 - 128", size=21, bold=True,
            color=BLACK)
    V.alg_set_out(sl, x + 1.74, y + 0.46, HEADS, ["3", "6", "4"], ["1", "2", "8"],
                  "-", above={1: "5", 2: "14"}, strikes=(1,),
                  answer=["2", "3", "6"], scale=0.58)
    textbox(sl, x + 0.25, y + 2.62, 4.45, 0.34,
            "Cross out, rename above, then subtract.", size=16, bold=True, color=RED,
            align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.25, y + 3.02, 4.45, "364 - 128 = 236", size=22, h=0.58)


YOU_DO = dict(
    you_do_title="Your turn: the written subtraction algorithm",
    you_do_steps=["First: line up the columns.",
                  "Next: subtract from the ones.",
                  "Then: rename when you cannot take away."],
    you_do_columns=[
        ("mild", "Mild", ["42 - 17", "63 - 28", "54 - 29"],
         "Enabling Scaffold - the columns are drawn for you."),
        ("warm", "Warm", ["354 - 128", "426 - 248", "532 - 176"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["600 - 247", "803 - 478", "Missing digits"],
         "Extension - renaming across a zero."),
    ],
    you_do_callout="Check every answer by adding it back on.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own sheet. Start on the colour I gave you.",
        "- Copy the set-out from the worked example, including the crossed-out digit.",
        "- Check each answer by adding it back to the number you took away.",
        "",
        "DO:",
        "- Hand out the sheets. Circulate and check for the strike and the rename.",
        "- Cold call two students to say the routine for one column each.",
        "",
        "WATCH FOR:",
        "- Students flipping a column to do big take small. Send them back to the",
        "  re-teach slide.",
    ],
)


SESSION_4 = dict(
    session=SESSION,
    lesson_label="Lesson 4",
    topic="Number: The Written Subtraction Algorithm",
    header_notes=[
        "SAY:",
        "- Yesterday we added with the written method. Today we subtract with it.",
        "- Same columns, same starting point, and renaming the other way.",
        "",
        "TEACHER NOTES:",
        "Week 6 Session 4. Renaming runs downwards today: 1 ten becomes 10 ones.",
        "Say rename, never borrow or trade, so the language matches Session 3.",
    ],
    review_focus="Money: Working Out Change",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Working out change from a dollar.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval, and it primes the part-part-whole idea for today.",
    ],
    reviews=[dr_model, dr_turn],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: One Ten Makes Ten Ones",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard. MAB blocks are optional.",
        "",
        "DO:",
        "- Have a ten rod and 10 ones cubes on the table if you have MAB.",
    ],
    launch=launch,
    intention="We are learning to subtract using the written algorithm, renaming "
              "when there are not enough ones.",
    criteria=["I can line up the digits in the right place value columns.",
              "I can subtract each column, starting at the ones.",
              "I can rename 1 ten as 10 ones when I cannot take away."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone. The third is today's new move.",
    ],
    word_a="Column",
    word_b="Difference",
    mini_a=mini_column,
    mini_b=mini_difference,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_column,
    vocab_b=vocab_difference,
    explore_title="The Written Subtraction Algorithm",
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
    exit_questions=("374 - 158", "521 - 286"),
    exit_blanks=["Answer: ____", "Cross out and rename above the column."],
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two subtractions. I want to see the crossed-out digits.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 374 - 158 = 216 (one rename). 521 - 286 = 235 (renames twice).",
        "",
        "WATCH FOR:",
        "- Boards with no strike. Revisit the routine at the start of Session 5.",
    ],
    reflect_criteria=["I can line up the digits in the right place value columns.",
                      "I can subtract each column, starting at the ones.",
                      "I can rename 1 ten as 10 ones when I cannot take away."],
    reflect_question="Turn and talk: what do we do when we cannot take the bottom "
                     "digit from the top?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner what we do when we cannot take away.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
    ],
    **YOU_DO
)
