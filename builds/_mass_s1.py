"""Week 8, Session 1 - Comparing Mass with Balance Scales (Year 3/4)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture, clock_face,
    digital_box, icon, step_chip, textbox, vocab_card,
)
import _mass_vis as V
from _mass_common import built, clock_review, hinge, reteach

SESSION = 1


# ======================================================================================
# Daily Review - reading time to the nearest minute
# ======================================================================================

def dr_model(prs):
    return clock_review(
        prs, "Daily Review: read this clock", 3, 47,
        "Short hand first, then count the minutes around the outside.", "teacher",
        [
            "SAY:",
            "- Daily Review first. Reading a clock to the nearest minute.",
            "- Watch me. The short hand is the hour hand.",
            "- It sits between 3 and 4, so the hour is 3 - not 4.",
            "- Now the long hand. I count around in fives, then the little marks.",
            "",
            "DO:",
            "- Point to the short hand, then trace the fives around the outside.",
            "",
            "CLICK 1 - the hour, read from the short hand.",
            "CLICK 2 - the minute numbers around the outside.",
            "CLICK 3 - counting on the last little marks.",
            "CLICK 4 - the digital time.",
            "",
            "TEACHER NOTES:",
            "The classic slip here is reading 3:47 as 4:47. The hour hand is nearly",
            "at 4, but it has not arrived, so the hour is still 3.",
        ],
        "The short hand is between 3 and 4, so the hour is 3.",
        "The long hand is 2 little marks past 45. 45, 46, 47.")


def dr_turn_a(prs):
    return clock_review(
        prs, "Your turn: what time is this?", 9, 8,
        "Write the digital time on your whiteboard.", "whiteboard",
        [
            "SAY:",
            "- Your turn on your whiteboard. Write this time as a digital time.",
            "- Short hand first, then count the minutes.",
            "",
            "DO:",
            "- 45 seconds, then chin it. Scan the room before you click.",
            "",
            "CLICK 1 - the hour.",
            "CLICK 2 - the minute numbers.",
            "CLICK 3 - counting on past 5.",
            "CLICK 4 - the digital time.",
            "",
            "WATCH FOR:",
            "- Boards showing 9:40. That is the long hand read as a number instead",
            "  of counted in fives.",
        ],
        "The short hand is just past 9, so the hour is 9.",
        "The long hand is 3 little marks past 5 minutes. 5, 6, 7, 8.")


def dr_turn_b(prs):
    return clock_review(
        prs, "Your turn: what time is this?", 12, 25,
        "Write the digital time on your whiteboard.", "whiteboard",
        [
            "SAY:",
            "- One more. Same two steps: hour first, then the minutes.",
            "",
            "DO:",
            "- 45 seconds, then chin it.",
            "",
            "CLICK 1 - the hour.",
            "CLICK 2 - the minute numbers.",
            "CLICK 3 - the minutes counted in fives.",
            "CLICK 4 - the digital time.",
            "",
            "WATCH FOR:",
            "- Boards showing 5:00 - the two hands have been swapped.",
        ],
        "The short hand is just past 12, so the hour is 12.",
        "The long hand is on 5, and 5 fives is 25 minutes.")


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 658 ÷ 4",
    icon_name="teacher",
    divisor="4",
    digits=["6", "5", "8"],
    quotient=["1", "6", "4"],
    steps=[
        dict(q=(0, "1"),
             text="6 hundreds divided by 4 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="Rename them into the tens column. 20 tens and 5 tens is 25 tens."),
        dict(q=(1, "6"),
             text="25 tens divided by 4 is 6 tens. 1 ten is left over."),
        dict(rn=(2, "1"), flag="1 ten becomes 10 ones",
             text="Rename it into the ones column. 10 ones and 8 ones is 18 ones."),
        dict(q=(2, "4"), rem=(3, "2"),
             text="18 ones divided by 4 is 4 ones, with 2 ones left over."),
    ],
    answer="658 ÷ 4 = 164 r 2",
    check="Check: 164 x 4 = 656, and 656 + 2 = 658",
    note_lines=[
        "SAY:",
        "- Watch me. 658 shared into 4 equal groups.",
        "- H, T and O sit over the dividend so I always know which unit I am in.",
        "- Start on the left, in the hundreds.",
        "- Whatever is left over gets RENAMED into the next column.",
        "",
        "CLICK 1 - 6 hundreds divided by 4 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so the tens column holds 25.",
        "CLICK 3 - 25 tens divided by 4 is 6 tens, 1 ten left.",
        "CLICK 4 - rename 1 ten as 10 ones, so the ones column holds 18.",
        "CLICK 5 - 18 ones divided by 4 is 4 ones, remainder 2.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry. The digit does not move sideways - it changes",
        "unit. 1 hundred becomes 10 tens; 1 ten becomes 10 ones.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 517 ÷ 3",
    icon_name="whiteboard",
    divisor="3",
    digits=["5", "1", "7"],
    quotient=["1", "7", "2"],
    steps=[
        dict(q=(0, "1"),
             text="5 hundreds divided by 3 is 1 hundred. 2 hundreds are left over."),
        dict(rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="20 tens and 1 ten is 21 tens."),
        dict(q=(1, "7"), text="21 tens divided by 3 is 7 tens. Nothing left over."),
        dict(q=(2, "2"), rem=(3, "1"),
             text="7 ones divided by 3 is 2 ones, with 1 one left over."),
    ],
    answer="517 ÷ 3 = 172 r 1",
    check="Check: 172 x 3 = 516, and 516 + 1 = 517",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. 517 shared into 3 equal groups.",
        "- Set out the division bracket and write H, T, O on top.",
        "",
        "DO:",
        "- 90 seconds. Walk the room before you click anything.",
        "",
        "CLICK 1 - 5 hundreds divided by 3 is 1 hundred, 2 hundreds left.",
        "CLICK 2 - rename 2 hundreds as 20 tens, so tens holds 21.",
        "CLICK 3 - 21 tens divided by 3 is 7 tens, nothing left.",
        "CLICK 4 - 7 ones divided by 3 is 2 ones, remainder 1.",
        "CLICK 5 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards with no small renamed digit. Ask them where the leftover went.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="4",
        digits=["6", "5", "8"],
        quotient=["1", "6", "4"],
        renames={1: "2", 2: "1"},
        remainder="2",
        answer="658 ÷ 4 = 164 r 2",
        hints=["6 hundreds divided by 4 is 1 hundred, 2 left over.",
               "Rename 2 hundreds as 20 tens, so tens holds 25.",
               "Rename 1 ten as 10 ones, so ones holds 18."],
    ),
    questions=[
        ("484 ÷ 4", "121"),
        ("375 ÷ 3", "125"),
        ("762 ÷ 6", "127"),
        ("857 ÷ 5", "171 r 2"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- Copy the set-out from the worked example on the left, headers and all.",
        "",
        "DO:",
        "- 6 minutes. Circulate and check the renamed digits are being written.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Question 1 needs no renaming at all. Questions 2 to 4 do.",
        "- Question 4 is the only one with a remainder.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.object_card(sl, 2.10, 2.20, 3.40, 1.20, "a big empty lunchbox",
                              sub="large, but full of air"),
                textbox(sl, 5.70, 2.20, 0.90, 1.20, "or", size=24, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE),
                V.object_card(sl, 6.80, 2.20, 3.40, 1.20, "a small rock",
                              sub="small, but solid"),
            )),
            capture(sl, lambda: V.balance(
                sl, 6.20, 3.70, w=4.20, tilt="right", left_label="lunchbox",
                right_label="rock")),
            capture(sl, lambda: V.rule_banner(
                sl, 2.60, 6.00, 8.10, "Bigger is not always heavier.", size=21)),
        ]

    return built(prs, "Which one is heavier?", "whiteboard", draw, [
        "SAY:",
        "- Here is a big empty lunchbox, and here is a small rock.",
        "- Which one do you think is heavier? Write box or rock on your board.",
        "- Some of you may be surprised by this one.",
        "",
        "DO:",
        "- Hold up both objects. Take whiteboard guesses before you click twice.",
        "- Then put them on a real balance so the class sees the rock go down.",
        "",
        "CLICK 1 - the two objects.",
        "CLICK 2 - the balance. The small rock goes DOWN.",
        "CLICK 3 - the big idea for today.",
        "",
        "WATCH FOR:",
        "- Students who guessed the lunchbox. That is exactly the idea we teach",
        "  into today, so make it feel like a good guess, not a wrong one.",
    ], prompt="Write your guess on your whiteboard: lunchbox or rock?")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_mass(sl, cx, cy, cw, ch):
    V.balance(sl, cx, cy + 0.22, w=3.00, tilt="right", left_label="cork",
              right_label="rock", label_size=13, col_h=0.95, base_w=1.30)
    textbox(sl, cx - 2.00, cy + 2.10, 4.00, 0.34, "how heavy something is",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_informal(sl, cx, cy, cw, ch):
    V.object_card(sl, cx - 1.95, cy + 0.52, 1.45, 1.00, "apple", label_size=16)
    textbox(sl, cx - 0.40, cy + 0.62, 0.60, 0.80, "=", size=30, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    V.cubes_row(sl, cx + 0.32, cy + 0.52, 6, cell=0.46, per_row=3, gap=0.08)
    textbox(sl, cx - 2.00, cy + 1.92, 4.00, 0.34, "6 cubes - all the same unit",
            size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words we will use all week.",
    "- Mass is how heavy something is. Not how big - how heavy.",
    "- An informal unit is an everyday object we use to measure with, like a cube.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Hold up a cube as you say informal unit.",
]


def vocab_mass(prs):
    def example(sl, x, y):
        V.balance(sl, x + 2.50, y + 0.10, w=3.20, tilt="right", left_label="cork",
                  right_label="rock", col_h=0.80)
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.34,
                "The rock side is DOWN.", size=16, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.object_card(sl, x + 0.30, y + 0.10, 2.30, 1.45, "big box",
                      sub="mostly air inside")
        V.object_card(sl, x + 3.20, y + 0.62, 1.20, 0.80, "rock", label_size=16)
        textbox(sl, x + 0.20, y + 1.72, 4.90, 0.34,
                "The rock is still the heavier one.", size=16, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Mass",
        "How heavy an object is. We find it by comparing or by measuring.",
        ["The balance shows which", "object has more mass."],
        ["How big something looks", "does not tell us its mass."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Mass. Say it with me.",
            "- Mass is how heavy something is.",
            "- On a balance, the side that goes down has more mass.",
            "- Size is a different thing. A big empty box has very little mass.",
            "",
            "DO:",
            "- Hold the two objects up again as you say the definition.",
            "",
            "WATCH FOR:",
            "- Students who say the bigger one every time. Hand them both objects.",
        ])


def vocab_informal_unit(prs):
    def example(sl, x, y):
        V.cubes_row(sl, x + 0.35, y + 0.30, 6, cell=0.44, per_row=6, gap=0.07)
        textbox(sl, x + 0.35, y + 0.90, 3.60, 0.34, "6 cubes - every unit the same",
                size=15, bold=True, color=GREEN)
        V.object_card(sl, x + 0.35, y + 1.35, 4.40, 0.62,
                      "The apple has the same mass as 6 cubes.", label_size=15)

    def nonexample(sl, x, y):
        V.cubes_row(sl, x + 0.35, y + 0.30, 3, cell=0.44, per_row=3, gap=0.07)
        V.clips_row(sl, x + 2.10, y + 0.42, 4, w=0.34, h=0.20, per_row=4)
        textbox(sl, x + 0.35, y + 0.90, 4.40, 0.34, "3 cubes AND 4 clips - mixed up",
                size=15, bold=True, color=RED)
        V.object_card(sl, x + 0.35, y + 1.35, 4.40, 0.62,
                      "A mixed count does not tell us the mass.", label_size=15,
                      fill=V.PALE_RED, line=RED)

    return vocab_card(
        prs, "Informal unit",
        "An everyday object we use to measure with - cubes, marbles or pasta.",
        ["Every unit is the same,", "so the count means something."],
        ["Mixing units breaks the", "count. Use one kind only."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Informal unit. Say it with me.",
            "- It is an everyday thing we measure with, like a cube or a marble.",
            "- The rule is: every unit has to be the same.",
            "- If I mix cubes and marbles, the number stops meaning anything.",
            "",
            "DO:",
            "- Hold up a tub of cubes, then a mixed handful, as you say each part.",
            "",
            "WATCH FOR:",
            "- Students who fill the pan with whatever is nearest. Point at the",
            "  non-example again.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        V.balance(sl, 9.30, 2.30, w=4.00, tilt="right", left_label="cork",
                  right_label="rock")
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 3.90, 0.80,
                        "One object on each side. Cork on the left, rock on the "
                        "right.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.15, "Step 2"),
                textbox(sl, 2.45, 3.22, 3.90, 0.80,
                        "The rock side went DOWN.", size=19, color=BLACK),
                _arrow(sl, 11.98, 3.42, MSO_SHAPE.DOWN_ARROW, "DOWN", RED),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.10, "Step 3"),
                textbox(sl, 2.45, 4.17, 3.90, 0.80,
                        "The cork side went UP.", size=19, color=BLACK),
                _arrow(sl, 6.35, 2.30, MSO_SHAPE.UP_ARROW, "UP", BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.00, 5.40, "The rock has more mass.",
                                size=24),
                V.rule_banner(sl, 0.95, 5.88, 5.40,
                              "The heavier side goes DOWN.", size=20),
            )),
        ]

    return built(prs, "Watch me: the heavier side goes down", "teacher", draw, [
        "SAY:",
        "- Watch me. I put the rock on one side and the cork on the other.",
        "- I am not counting anything yet. I just want to know which is heavier.",
        "- The rock side goes DOWN. The cork side goes UP.",
        "- So the rock has more mass.",
        "",
        "DO:",
        "- Point to the down pan, then the up pan, as each arrow appears.",
        "- Say the rule twice: the heavier side goes down.",
        "",
        "CLICK 1 - one object on each side.",
        "CLICK 2 - the rock side goes down.",
        "CLICK 3 - the cork side goes up.",
        "CLICK 4 - the answer and the rule.",
        "",
        "TEACHER NOTES:",
        "This is direct comparison - no units yet. The balance answers heavier or",
        "lighter without any number at all.",
    ], prompt="One object on each side. Which way does the balance tip?")


def _arrow(sl, x, y, kind, label, colour):
    arrow = add_shape(sl, kind, x, y, 0.34, 0.70)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = colour
    arrow.line.fill.background()
    tag = textbox(sl, x - 0.43, y + 0.76, 1.20, 0.32, label, size=15, bold=True,
                  color=colour, align=PP_ALIGN.CENTER)
    return arrow, tag


def i_do_2(prs):
    def draw(sl):
        V.balance(sl, 9.30, 2.10, w=4.00, tilt="level", left_label="apple",
                  right_label="cubes")
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.20, "Step 1"),
                textbox(sl, 2.45, 2.27, 3.90, 0.80,
                        "Put the apple on one side of the balance.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.15, "Step 2"),
                textbox(sl, 2.45, 3.22, 3.90, 0.80,
                        "Add cubes to the other side until it sits level.",
                        size=19, color=BLACK),
                V.cubes_row(sl, 7.85, 4.55, 6, cell=0.46, per_row=6, gap=0.09),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.10, "Step 3"),
                textbox(sl, 2.45, 4.17, 3.90, 0.80,
                        "Count the cubes: 1, 2, 3, 4, 5, 6.", size=19, color=BLACK),
                [textbox(sl, 7.85 + i * 0.55, 5.08, 0.46, 0.30, str(i + 1),
                         size=16, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
                 for i in range(6)],
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 5.00, 5.40,
                                "The apple = 6 cubes", size=26),
                V.rule_banner(sl, 0.95, 5.88, 5.40,
                              "Use the SAME unit every time.", size=20),
            )),
        ]

    return built(prs, "Watch me: how heavy? count the units", "teacher", draw, [
        "SAY:",
        "- Now I want to know HOW heavy, not just which one is heavier.",
        "- I put the apple on one side and add cubes until the balance sits level.",
        "- Then I count the cubes: 1, 2, 3, 4, 5, 6.",
        "- We say the apple has the same mass as 6 cubes. The cube is our unit.",
        "",
        "DO:",
        "- Add cubes one at a time on a real balance and count aloud with the class.",
        "",
        "CLICK 1 - the apple goes on.",
        "CLICK 2 - cubes are added until it is level.",
        "CLICK 3 - counting the cubes.",
        "CLICK 4 - the answer and the rule.",
        "",
        "MISCONCEPTION:",
        "Some students fill the pan with anything to hand. If the units are mixed",
        "the count means nothing. One kind of unit only - all cubes, all marbles.",
    ], prompt="Same object, but now we want a number. What do we count?")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        V.balance(sl, 3.30, 2.10, w=3.20, tilt="right", left_label="pencil case",
                  right_label="book", label_size=12)
        return [
            capture(sl, lambda: _arrow(sl, 5.70, 3.10, MSO_SHAPE.DOWN_ARROW,
                                       "DOWN", RED)),
            capture(sl, lambda: (
                textbox(sl, 6.80, 2.25, 5.40, 0.34, "pencil case", size=16,
                        bold=True, color=CHALK),
                V.cubes_row(sl, 6.80, 2.62, 5, cell=0.40, per_row=5, gap=0.07),
                textbox(sl, 6.80, 3.25, 5.40, 0.34, "book", size=16, bold=True,
                        color=CHALK),
                V.cubes_row(sl, 6.80, 3.62, 12, cell=0.40, per_row=12, gap=0.07,
                            fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.80, 4.35, 4.80, "The book", size=28),
                icon(sl, "tick", 11.80, 4.32, 0.72),
            )),
        ]

    return hinge(
        prs,
        "Which is heavier: pencil case or book?",
        "Look at which side of the balance went DOWN. Write your answer.",
        draw,
        "Choosing the side that went UP",
        "The up side looks light and floaty, so students read it as the lighter "
        "one and then pick it as the answer to a heavier question. Send them back "
        "to the cubes: the book needed 12 and the pencil case only 5, so the book "
        "has more mass - and more mass pushes its side DOWN.",
        [
            "SAY:",
            "- Whiteboards up. Which is heavier - the pencil case or the book?",
            "- The pencil case is on the left, the book is on the right.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan every board before clicking.",
            "",
            "CLICK 1 - the book side went down.",
            "CLICK 2 - the cube counts, showing why.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write book. Move to the We Do.",
            "PIVOT if a group writes pencil case - they are reading the up side as",
            "the answer. Use the optional re-teach slide that follows, then",
            "re-check with a new balance before moving on.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.balance(sl, 4.00, 2.30, w=4.40, tilt="right", left_label="grape",
                  right_label="watermelon")
        textbox(sl, 1.90, 4.45, 4.20, 0.34, "A seesaw works the same way.",
                size=18, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.rule_banner(sl, 7.20, 2.70, 5.10, "Heavier child sits LOWER.", size=20)
        textbox(sl, 7.20, 3.45, 5.10, 1.40,
                ["The watermelon side is on the ground.",
                 "The grape side is up in the air.",
                 "Down means heavier. Every time."],
                size=19, color=BLACK, space_after=8)
        textbox(sl, 0.95, 5.60, 11.40, 0.45,
                "Re-check together: the watermelon side is down. Which is heavier?",
                size=21, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Think of a seesaw",
                   "Picture a seesaw in the park. Who ends up closest to the ground?",
                   draw, [
                       "SAY:",
                       "- Another way to see it. Think of a seesaw in the park.",
                       "- The heavier child sits LOWER, closer to the ground.",
                       "- The lighter one goes up in the air.",
                       "- A balance works exactly the same way. Down means heavier.",
                       "",
                       "DO:",
                       "- Mime a seesaw with your hands - one hand low, one high.",
                       "- Re-check with the watermelon before you move on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        V.balance(sl, 3.30, 2.20, w=3.20, tilt="level", left_label="orange",
                  right_label="8 cubes", label_size=12)
        V.cubes_row(sl, 2.10, 4.35, 8, cell=0.40, per_row=8, gap=0.07)
        textbox(sl, 1.20, 4.90, 4.20, 0.34, "Done for you: the orange = 8 cubes",
                size=16, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
        V.object_card(sl, 1.20, 5.45, 4.20, 0.90, "Your turn: the eraser",
                      sub="lighter than the orange", label_size=17)
        return [
            capture(sl, lambda: (
                step_chip(sl, 6.60, 2.20, "Step 1"),
                textbox(sl, 8.10, 2.27, 4.30, 0.80,
                        "The eraser is LIGHTER than the orange.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: (
                step_chip(sl, 6.60, 3.15, "Step 2"),
                textbox(sl, 8.10, 3.22, 4.30, 0.80,
                        "Lighter means less mass, so it needs FEWER cubes.",
                        size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                V.cubes_row(sl, 6.60, 4.20, 3, cell=0.40, per_row=3, gap=0.07),
                textbox(sl, 8.10, 4.20, 4.30, 0.40, "about 3 cubes", size=19,
                        bold=True, color=ORANGE),
                V.answer_banner(sl, 6.60, 4.90, 5.60,
                                "Fewer - lighter means less mass.", size=22),
                V.rule_banner(sl, 6.60, 5.78, 5.60,
                              "Lighter object, fewer units.", size=20),
            )),
        ]

    return built(prs, "Together: more or fewer cubes?", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. On the left, the orange balanced 8 cubes.",
        "- The eraser is lighter than the orange.",
        "- Will the eraser need MORE cubes or FEWER cubes? And why?",
        "",
        "DO:",
        "- 90 seconds with a partner, then cold call two pairs.",
        "- Ask for the reason, not just the word.",
        "",
        "CLICK 1 - the eraser is lighter.",
        "CLICK 2 - lighter means less mass.",
        "CLICK 3 - about 3 cubes, and the answer.",
        "",
        "WATCH FOR:",
        "- Pairs who say more because an eraser is small. Small is not the same as",
        "  needing more cubes - ask them which is heavier first.",
    ], prompt="With your partner: will the eraser need more cubes or fewer?",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.12, 11.45, 0.36,
                "The SAME glue stick, measured two ways:", size=19, bold=True,
                color=CHALK)
        return [
            capture(sl, lambda: (
                textbox(sl, 0.95, 2.62, 2.50, 0.40, "4 cubes", size=20, bold=True,
                        color=ORANGE),
                V.cubes_row(sl, 3.60, 2.55, 4, cell=0.62, per_row=4, gap=0.09),
            )),
            capture(sl, lambda: (
                textbox(sl, 0.95, 3.48, 2.50, 0.40, "12 paperclips", size=20,
                        bold=True, color=BLUE),
                V.clips_row(sl, 3.60, 3.52, 12, w=0.1833, h=0.30, per_row=12,
                            gap=0.05),
            )),
            capture(sl, lambda: (
                textbox(sl, 3.60, 3.94, 4.60, 0.32,
                        "Both rows are exactly the same length.", size=15,
                        bold=True, color=CHALK),
                V.answer_banner(sl, 0.95, 4.42, 6.60,
                                "No - the mass did not change.", size=26),
                icon(sl, "tick", 7.75, 4.40, 0.72),
                textbox(sl, 8.90, 4.48, 3.85, 0.70,
                        "A paperclip is smaller, so you need more of them.",
                        size=17, bold=True, color=CHALK),
            )),
        ]

    return hinge(
        prs,
        "Did the glue stick get heavier?",
        "Mia measured the same glue stick with cubes, then with paperclips.",
        draw,
        "Thinking 12 paperclips is heavier than 4 cubes",
        "Students compare the two counts as plain numbers: 12 is bigger than 4, so "
        "it must be heavier. But the counts are in different units. A paperclip is "
        "much smaller than a cube, so it takes many more of them to reach the same "
        "mass. Smaller unit, bigger number - the glue stick never changed.",
        [
            "SAY:",
            "- Hinge question. Mia measures the SAME glue stick two ways.",
            "- With cubes it takes 4. With paperclips it takes 12.",
            "- Did the glue stick get heavier? Thumbs up for yes, down for no.",
            "",
            "DO:",
            "- 15 seconds thinking time, then thumbs. Scan before you click.",
            "",
            "CLICK 1 - 4 cubes.",
            "CLICK 2 - 12 paperclips, the same total length.",
            "CLICK 3 - the answer, and why.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more thumb DOWN. This is the key idea",
            "of the lesson, so take one explanation aloud before moving on.",
            "PIVOT if thumbs go up - use the optional re-teach slide that follows,",
            "then re-check with 6 big blocks and 20 small blocks.",
        ],
        icon_name="thumb")


def reteach_2(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.20, 3.40, 0.40, "5 marbles", size=20, bold=True,
                color=ORANGE)
        V.cubes_row(sl, 4.50, 2.14, 5, cell=0.70, per_row=5, gap=0.10)
        textbox(sl, 0.95, 3.20, 3.40, 0.40, "20 tiny beads", size=20, bold=True,
                color=BLUE)
        V.clips_row(sl, 4.50, 3.28, 20, w=0.138, h=0.24, per_row=20, gap=0.06)
        textbox(sl, 4.50, 3.75, 4.00, 0.34, "The same jar, both times.", size=15,
                bold=True, color=CHALK)
        V.rule_banner(sl, 2.40, 4.40, 8.50,
                      "Smaller unit, bigger number. The mass did not change.",
                      size=20)
        textbox(sl, 0.95, 5.35, 11.40, 0.85,
                ["Fill a jar with marbles, then fill the same jar with tiny beads.",
                 "You need many more beads - but the jar never got bigger."],
                size=19, color=BLACK, align=PP_ALIGN.CENTER, space_after=8)
        textbox(sl, 0.95, 6.30, 11.40, 0.45,
                "Re-check: the same book is 6 big blocks or 20 small blocks. Did it "
                "get heavier?", size=19, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)

    return reteach(prs, "Smaller unit, bigger number",
                   "Same jar, two different units. Watch what happens to the count.",
                   draw, [
                       "SAY:",
                       "- Picture filling a jar with marbles, then with tiny beads.",
                       "- You need lots more beads than marbles to fill the same jar.",
                       "- But the jar is exactly the same jar. Nothing got bigger.",
                       "- Smaller unit, bigger number. The mass did not change.",
                       "",
                       "DO:",
                       "- Hold up a marble and a tiny bead side by side.",
                       "- Re-check with the book before you move on.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "Which is heavier?", size=20, bold=True,
            color=BLACK)
    V.balance(sl, x + 2.45, y + 0.42, w=2.80, tilt="right", left_label="pencil",
              right_label="book", label_size=12)
    textbox(sl, x + 0.25, y + 2.48, 4.45, 0.34,
            "The book side is DOWN, so circle the book.", size=15, color=RED,
            align=PP_ALIGN.CENTER)
    V.cubes_row(sl, x + 1.62, y + 2.88, 6, cell=0.36, per_row=6, gap=0.06)
    textbox(sl, x + 0.25, y + 3.34, 4.45, 0.34, "The apple = 6 cubes.", size=15,
            color=CHALK, align=PP_ALIGN.CENTER)


YOU_DO = dict(
    you_do_title="Your turn: comparing mass",
    you_do_steps=["First: circle the heavier object.",
                  "Next: count the units.",
                  "Then: answer the same-unit question."],
    you_do_columns=[
        ("mild", "Mild", ["Circle heavier", "Count cubes", "More or fewer?"],
         "Enabling Scaffold - the balances are drawn for you."),
        ("warm", "Warm", ["Circle 3 pairs", "Count units", "Why same unit?"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Order 3 objects", "6 cubes or 15 beads?"],
         "Extension - ordering and reasoning."),
    ],
    you_do_callout="Heavier goes DOWN. Same unit every time.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- First circle the heavier object in each pair.",
        "- Next count the units. Then answer the same-unit question.",
        "",
        "DO:",
        "- Hand out the sheets. Take the support group to the scaffold with you and",
        "  do the first balance together.",
        "- Circulate and listen for same-unit reasoning, not just answers.",
        "",
        "WATCH FOR:",
        "- Students who circle the up side. Send them back to the worked example.",
    ],
)


SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Mass: Comparing Mass with Balance Scales",
    header_notes=[
        "SAY:",
        "- This week is all about mass - how heavy something is.",
        "- Today we compare two objects and find out which one has more mass.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 1 of 5. Some of you may remember balance scales from",
        "earlier years; if this feels new, that is okay - we build it together.",
        "This lesson lays the foundation: comparing mass, and why one fixed unit",
        "matters. Set up 4 to 6 balance stations with one tub of a single informal",
        "unit each so groups can rotate.",
    ],
    review_focus="Reading Time to the Nearest Minute",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Reading a clock to the nearest minute.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier this term. Keep it brisk and low stakes.",
    ],
    reviews=[dr_model, dr_turn_a, dr_turn_b],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Bigger or Heavier?",
    launch_materials="A big empty lunchbox, a small rock, one balance scale",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard, and I need two objects.",
        "",
        "DO:",
        "- Have a big empty lunchbox and a small heavy rock ready at the front.",
        "- Have one balance scale set up so the class can see the result.",
    ],
    launch=launch,
    intention="We are learning to compare mass using balance scales and "
              "informal units.",
    criteria=["I can tell which object is heavier or lighter on a balance scale.",
              "I can measure an object's mass by counting informal units.",
              "I can explain why we must use the same unit every time."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is just reading the",
        "down side. The second adds counting. The third asks for reasoning and is",
        "the one the hinge questions check.",
    ],
    word_a="Mass",
    word_b="Informal unit",
    mini_a=mini_mass,
    mini_b=mini_informal,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_mass,
    vocab_b=vocab_informal_unit,
    explore_title="Comparing Mass with Balance Scales",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, and later your sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
        "- Set the balance stations out now so the You Do can start straight away.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    exit_prompt="Answer both on your whiteboard. Show how you know.",
    exit_questions=("A toy car balances 5 cubes. A ball balances 9 cubes. Which "
                    "has more mass?",
                    "The same rubber balances 6 cubes OR 15 beads. Why does it "
                    "take more beads?"),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=19,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. Each one needs a reason as well as an answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: the ball has more mass, because it took more of the same unit.",
        "The bead is smaller than the cube, so it takes more of them - the rubber",
        "did not change.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by. Students who say the rubber got",
        "  heavier need the smaller-unit idea again at the start of Session 2.",
    ],
    reflect_criteria=["I can tell which object is heavier or lighter on a balance.",
                      "I can measure an object's mass by counting informal units.",
                      "I can explain why we must use the same unit every time."],
    reflect_question="Turn and talk: why must we use the same unit every time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why the unit has to stay the same.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Tomorrow we meet grams and kilograms - the units the whole world agrees",
        "on, so nobody has to argue about cubes or marbles again.",
    ],
    **YOU_DO
)
