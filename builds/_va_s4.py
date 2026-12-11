"""
Session 4 - Choose the Column Method: review and application (Year 3/4, Term 4
Week 4).

No new concept. The explicit teaching revisits the moves students wobble on -
the double rename in subtraction and adding the renamed tens in multiplication -
inside word problems, and the core activity asks students to choose which of
the week's three column moves a situation needs.

Core: VC2M4N09 / VC2M3N08 - model practical additive and multiplicative
problems, formulate a number sentence, choose a strategy and interpret the
answer in context; VC2M4N06 - written strategies.

Floor: VC2M2N06 - money problems in whole dollars, choosing the operation and
justifying it ("I knew the total and one part, so I subtracted"). Ceiling:
VC2M5N07 - division, interpreting the remainder in context; VC2M5N08 -
reasonableness.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture,
    div_frame, div_quotient, div_remainder, div_rename, textbox,
)
import _frac_vis as V
import _w6as_vis as A
import _va_vis as VA
from _va_vis import alg_slide, mini_set_out, option_row, ring, step_at, word_bar
from _va_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)


# ======================================================================================
# Daily Review - place value: even numbers are divisible by 2
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Odd and Even",
        "Answer on your whiteboard. Be ready to say why.",
        [
            {"q": "Is 46 odd or even? How do you know?",
             "a": "Even. 6 ones make 3 pairs."},
            {"q": "Can 37 counters be shared into 2 equal groups?",
             "a": "No. 18 each and 1 left over."},
            {"q": "Which are divisible by 2?   58,  63,  90,  125",
             "a": "58 and 90"},
            {"q": "Why does only the ones digit decide?",
             "a": "Every ten is 5 pairs."},
        ],
        [
            "SAY:",
            "- Daily Review. Place value: odd and even numbers.",
            "- An even number can be shared into 2 equal groups with nothing left.",
            "- Write it... chin it... show me. Be ready to say why.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "- After number 4, cold call: Why does 10 always split into pairs?",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Every ten is 5 pairs, so tens and hundreds are always even. Only the",
            "ones digit can leave one counter without a partner. That is why even",
            "numbers end in 0, 2, 4, 6 or 8 and are divisible by 2.",
            "",
            "WATCH FOR:",
            "- Number 3: 125 chosen because it is big or has a 2 in it.",
        ],
        question_size=20,
        answer_size=21,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Subtract and Multiply",
        [
            {"q": "734 - 358", "a": "376. Check: 376 + 358 = 734"},
            {"q": "46 × 3", "a": "138"},
        ],
        [
            "SAY:",
            "- Do Now. One take away and one times from this week.",
            "- Set each out in columns. Write it... chin it... show me.",
            "",
            "DO:",
            "- 3 minutes. Scan boards before each click.",
            "",
            "CLICK 1 - 376 and the check.",
            "CLICK 2 - 138.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Sessions 2 and 3. 734 - 358 renames twice; 46 x 3",
            "renames 1 ten. Note who misses each - they are today's I Do focus.",
        ],
    )


# ======================================================================================
# Number Fluency - multiples of 9, back and beyond 90
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 9"

FLUENCY_MODEL = dict(
    title="I Do: Counting Back in Nines",
    icon_name="teacher",
    prompt="Count back from 90. Watch the tens and the ones.",
    items=[90, 81, 72, 63, 54, 45, 36, 27, 18, 9],
    step_text="-9",
    steps=[
        {"show": [0, 1], "flag": 1, "flag_text": "1 ten = 10 ones",
         "text": "90 - 9: no ones. Rename 1 ten as 10 ones. 10 - 9 = 1, so 81."},
        {"show": [2, 3, 4], "text": "72, 63, 54. Take 10, then add 1 back."},
        {"show": [5, 6, 7, 8, 9], "text": "45, 36, 27, 18, 9."},
    ],
    rule="Counting back, the tens go down 1 and the ones go up 1.",
    note_lines=[
        "SAY:",
        "- Yesterday we counted up in nines. Today we count back from 90.",
        "- 90 take away 9. No ones, so 1 ten becomes 10 ones. 10 take 9 is 1. 81.",
        "- A quick way: take 10, add 1 back. 72, 63, 54.",
        "- All the way back to 9.",
        "",
        "DO:",
        "- Choral count each box as it appears: everyone, together, on three.",
        "",
        "CLICK 1 - 90 and 81, and the rename.",
        "CLICK 2 - 72, 63, 54.",
        "CLICK 3 - the rest of the sequence to 9.",
        "CLICK 4 - the pattern.",
        "",
        "TEACHER NOTES:",
        "Take 10, add 1 is the inverse of yesterday's add 10, take 1.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Past 90",
    icon_name="whiteboard",
    items=[90, 99, None, 117, 126, None, 144, None, 162, 171],
    step_text="+9",
    prompt="Keep counting in nines past 90. Write the three missing numbers.",
    steps=[
        {"fill": [(2, "108")], "flag": 2, "flag_text": "10 tens = 1 hundred",
         "text": "99 + 9: add 10 to get 109, take 1: 108. The tens made a hundred."},
        {"fill": [(5, "135")], "text": "126 + 9 = 135."},
        {"fill": [(7, "153")], "text": "144 + 9 = 153."},
    ],
    rule="The digits still add to 9:  1 + 0 + 8,  1 + 3 + 5,  1 + 5 + 3.",
    note_lines=[
        "SAY:",
        "- Your turn. Count on in nines past 90 and fill the three red boxes.",
        "- Add 10, take 1 still works.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 108, 135 and 153.",
        "",
        "CLICK 1 - 108, and the rename.",
        "CLICK 2 - 135.",
        "CLICK 3 - 153.",
        "CLICK 4 - the digit-sum check.",
        "",
        "WATCH FOR:",
        "- Boards showing 1008 or 98 for the first box. Ask: what is 10 tens?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 9",
    worked=dict(
        items=[207, 216, 225, None, None],
        step_text="+9",
        answers={3: "234", 4: "243"},
        caption="207, 216, 225, 234, 243",
        hints=[
            "First, find the jump: 216 - 207 = 9.",
            "Next, add 10, then take 1.",
            "Then, check: the digits add to 9.",
        ],
    ),
    questions=[
        ("90, 81, 72, __, __", "63, 54"),
        ("99, 108, __, __", "117, 126"),
        ("54, __, 36, __, 18", "45, 27"),
        ("126, 135, __, __", "144, 153"),
        ("180, 171, __, __", "162, 153"),
        ("Is 117 a multiple of 9?", "Yes: 1 + 1 + 7 = 9."),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Some go up, some go back. Check that the digits add to 9.",
        "- Number 6: use the digit check.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 5 starts at 180 (20 nines) and counts back.",
        "99: 9 + 9 = 18, then 1 + 8 = 9 - add the digits again.",
    ],
)


# ======================================================================================
# Launch - which move?
# ======================================================================================

STORIES = [
    ("A farm has 248 sheep. It buys 175 more. How many now?", "+  Add",
     "joining two amounts", ORANGE),
    ("A shop had 403 pies. It sold 168. How many are left?", "-  Subtract",
     "taking away a part", BLUE),
    ("6 boxes each hold 24 eggs. How many eggs?", "×  Multiply",
     "equal groups", VA.TEAL),
]


def launch(prs):
    def draw(sl):
        steps = []
        for i, (story, op, why, colour) in enumerate(STORIES):
            y = 2.20 + i * 1.18
            V.panel(sl, 0.80, y, 7.60, 1.00)
            textbox(sl, 0.98, y, 7.30, 1.00, story, size=21, bold=True, color=BLACK,
                    anchor=MSO_ANCHOR.MIDDLE)

            def chip(y=y, op=op, why=why, colour=colour):
                band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 8.65, y, 4.00, 1.00)
                band.fill.solid()
                band.fill.fore_color.rgb = colour
                band.line.fill.background()
                textbox(sl, 8.65, y + 0.08, 4.00, 0.50, op, size=24, bold=True,
                        color=WHITE, align=PP_ALIGN.CENTER)
                textbox(sl, 8.65, y + 0.54, 4.00, 0.40, why, size=16, bold=True,
                        color=WHITE, align=PP_ALIGN.CENTER)
            steps.append(capture(sl, chip))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.80, 5.90, 11.85,
            "Read the story. Ask: am I joining, taking away or making equal groups?",
            size=20, h=0.66)))
        return steps

    return built(
        prs, "Which Move?", "turntalk", draw,
        [
            "SAY:",
            "- Three stories. Do not work them out yet. Just decide: add, take away",
            "  or times?",
            "- Turn and tell for each one, then I will reveal it.",
            "- Use the stem: I used ... because ...",
            "",
            "DO:",
            "- After each turn and tell, cold call one pair before the click.",
            "",
            "CLICK 1 - the sheep: add.",
            "CLICK 2 - the pies: subtract.",
            "CLICK 3 - the eggs: multiply.",
            "CLICK 4 - the question to ask every time.",
            "",
            "TEACHER NOTES:",
            "Choosing and justifying the operation is the VC2M2N06 elaboration: I used",
            "subtraction because I knew the total and one part. Every student can",
            "join in, whatever their calculating.",
        ],
        prompt="Which column move does each story need?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_estimate(sl, cx, top, cw, ch):
    A.round_line(sl, cx - 1.80, top + 1.00, 3.60, 300, 400, 386,
                 note="386 is about 400", label_size=16)


def mini_reasonable(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.10, top + 0.20, 4.20, 0.46, "47 × 6 = 282", size=22,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 0.70, 4.20, 0.40, "about 50 × 6 = 300", size=17,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 1.25, 4.20, 0.46, "47 × 6 = 2442 ?", size=22,
            bold=True, color=RED, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 1.75, 4.20, 0.40, "far too big", size=17,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Estimate. A close guess, using rounded numbers.",
    "- Reasonable. An answer that makes sense - close to the estimate.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "Every answer today gets an estimate check. It is how students catch a",
    "missed rename without being told.",
]


def vocab_estimate(prs):
    def example(sl, x, y, w, h):
        A.round_line(sl, x + 0.40, y + 1.05, 4.50, 300, 400, 386, label_size=17)
        textbox(sl, x + 0.10, y + 1.95, 5.10, 0.46, "386 + 210 is about 400 + 200 = 600",
                size=17, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.30, 5.10, 0.70, "386 + 210 = ?", size=30,
                bold=True, color=CHALK)
        textbox(sl, x + 0.10, y + 1.10, 5.10, 0.90,
                ["\"I think it is 50.\"", "A wild guess is not an estimate."],
                size=19, color=RED)

    return vocab_card(
        prs, "Estimate",
        "A close answer we work out with rounded numbers, to check the exact one.",
        ["Round each number,", "then work it out in your head."],
        ["A guess with no", "rounding behind it."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Estimate. Say it with me.",
            "- To estimate, we round the numbers so the sum is easy. 386 is about",
            "  400. 210 is about 200. So the answer is about 600.",
            "- Non-example: a wild guess is not an estimate - there is no rounding.",
            "",
            "DO:",
            "- Ask: estimate 298 + 405. Write it... chin it... show me. Expect 700.",
        ])


def vocab_reasonable(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.25, 5.10, 2.20,
                ["47 × 6 = 282", "Estimate: 50 × 6 = 300.",
                 "282 is close to 300."], size=21, bold=True, color=GREEN,
                space_after=8)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.25, 5.10, 2.20,
                ["47 × 6 = 2442", "Estimate: 50 × 6 = 300.",
                 "2442 is far from 300."], size=21, bold=True, color=RED,
                space_after=8)

    return vocab_card(
        prs, "Reasonable",
        "An answer is reasonable when it makes sense: it is close to the estimate.",
        ["Close to the estimate,", "so it is reasonable."],
        ["Far from the estimate,", "so something went wrong."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Reasonable. Say it with me.",
            "- 47 times 6 is about 50 times 6, which is 300. 282 is close. It is",
            "  reasonable.",
            "- 2442 is far too big. That student wrote 24 and 42 side by side.",
            "",
            "DO:",
            "- Ask: is 600 a reasonable answer for 298 + 405? Thumbs up or down,",
            "  voices off. Expect thumbs down: the estimate is 700.",
            "",
            "TEACHER NOTES:",
            "A reasonable answer can still be wrong. The estimate only catches big",
            "mistakes - students still check the columns.",
        ])


# ======================================================================================
# I Do - the double rename in context, then a two-step problem
# ======================================================================================

def i_do_1(prs):
    return alg_slide(
        prs, "I Do: The Sheep", "teacher",
        ["5", "3", "2"], ["2", "7", "8"], "-",
        [
            {"text": "Read and choose: sold means taking away. 532 - 278."},
            {"text": "Estimate first: 530 - 280 = 250."},
            {"ring": 2, "strike": [1], "above": {1: "2", 2: "12"}, "ans": (2, "4"),
             "flag": "1 ten becomes 10 ones",
             "text": "Ones: 2 - 8? Rename 1 ten. 12 - 8 = 4."},
            {"ring": 1, "strike": [0], "astrike": [(1, 0)],
             "above": {1: (1, "12"), 0: "4"}, "ans": (1, "5"),
             "flag": "1 hundred becomes 10 tens",
             "text": "Tens: 2 - 7? Rename 1 hundred. 12 - 7 = 5."},
            {"ring": 0, "ans": (0, "2"),
             "text": "Hundreds: 4 - 2 = 2. 254 is close to 250. Reasonable."},
        ],
        "254 sheep are left.",
        [
            "SAY:",
            "- A farm had 532 sheep. 278 were sold. How many are left?",
            "- First I choose. Sold means taking away, so 532 take away 278.",
            "- Before I calculate I estimate: 530 take away 280 is 250.",
            "- Ones: 2 take away 8? Rename 1 ten. 12 take away 8 is 4.",
            "- Tens: now only 2 tens. 2 take away 7? Rename 1 hundred: 12 tens.",
            "  12 take away 7 is 5.",
            "- Hundreds: 4 take away 2 is 2. 254 - close to my estimate.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is happening in the story? Some sheep leave. Taking away.",
            "- Which number goes on top? The total, 532. You always start with it.",
            "- Does my answer make sense? 254 is close to 250. Yes.",
            "",
            "CHECK (mid-model): before click 2 - boards: estimate 530 take away 280. Write it... chin it... show me. Expect 250.",
            "",
            "CLICK 1 - choose the operation.",
            "CLICK 2 - estimate.",
            "CLICK 3 - the ones, with a rename.",
            "CLICK 4 - the tens, with a rename.",
            "CLICK 5 - the hundreds and the reasonableness check.",
            "CLICK 6 - the answer in words.",
            "",
            "TEACHER NOTES:",
            "Review of Session 2's double rename - the move most students wobble on.",
            "Answer in words: the question asked about sheep, so the answer is sheep.",
        ],
        prompt="A farm had 532 sheep. 278 were sold. How many are left?",
        answer_size=24,
    )


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: mini_set_out(
                sl, 1.40, 2.20, ["", "3", "6"], ["", "", "7"], "×", above={1: "4"},
                answer=["2", "5", "2"], scale=0.50))
            + step_at(sl, 6.65, 2.25, 1, "Step one: 7 trays of 36 is equal groups. "
                      "36 × 7 = 252."),
            capture(sl, lambda: word_bar(sl, 1.00, 4.45, 5.00, 252, 189, 63, hide="b",
                                         a_label="sold", b_label="left",
                                         whole_label="baked", size=18, h=0.44))
            + step_at(sl, 6.65, 3.15, 2, "Step two: sold means take away. 252 - 189."),
            capture(sl, lambda: mini_set_out(
                sl, 4.30, 2.20, ["2", "5", "2"], ["1", "8", "9"], "-",
                above={2: "12", 1: "14", 0: "1"}, strikes=(0, 1),
                answer=["", "6", "3"], scale=0.50))
            + step_at(sl, 6.65, 4.05, 3, "Rename twice: 12 - 9 = 3, 14 - 8 = 6. "
                      "That is 63."),
            step_at(sl, 6.65, 4.95, 4, "Check: about 250 - 190 = 60. 63 is close."),
            V.answer_banner(sl, 6.65, 5.95, 6.05, "63 muffins are left.", size=24,
                            h=0.62),
        ]

    return built(
        prs, "I Do: Two Steps", "teacher", draw,
        [
            "SAY:",
            "- A bakery bakes 7 trays of 36 muffins. It sells 189. How many are left?",
            "- This story has two steps. First the baking: 7 equal trays of 36.",
            "- 36 times 7. 6 times 7 is 42: write 2, rename 4 tens. 3 times 7 is 21",
            "  tens, and 4 more is 25 tens. 252 muffins.",
            "- Then the selling: 252 take away 189.",
            "- Rename twice: 12 take away 9 is 3, 14 take away 8 is 6. 63.",
            "- Check: about 250 take away 190 is 60. 63 is close.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What do I need to find first? How many were baked.",
            "- Have I answered the question? It asks how many are left, not baked.",
            "",
            "CHECK (mid-model): before click 2 - turn and tell: what does the second step ask? Expect take away the 189 sold.",
            "",
            "CLICK 1 - step one: multiply.",
            "CLICK 2 - step two: the bar model.",
            "CLICK 3 - the subtraction.",
            "CLICK 4 - the estimate check.",
            "CLICK 5 - the answer in words.",
            "",
            "TEACHER NOTES:",
            "Review of Session 3 (renamed tens added after multiplying) inside a",
            "two-step problem. Success criterion 2.",
        ],
        prompt="A bakery bakes 7 trays of 36 muffins. It sells 189. How many are left?",
        prompt_size=20,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "425 + 168"), ("B", "425 - 168"), ("C", "168 - 425"),
               ("D", "425 × 168")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=24)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "B - 425 - 168 = 257",
                                      size=24, h=0.62)),
            capture(sl, lambda: word_bar(sl, 7.70, 3.75, 4.70, 425, 168, 257,
                                         hide="b", a_label="gave away",
                                         b_label="left", size=17, h=0.40)
                    + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                               ["He knows the total and one part.",
                                "Total take away the part."],
                               size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which number sentence fits?",
        "Sam had 425 stickers. He gave away 168. How many does he have now?",
        draw,
        "Thinking order does not matter in subtraction",
        "Students who choose C put the smaller number first because it looks "
        "easier. But subtraction starts with the total: 425 stickers, then 168 "
        "leave. 168 - 425 asks for more than Sam has. A adds because of the "
        "words how many.",
        [
            "SAY:",
            "- Sam had 425 stickers. He gave away 168. How many does he have now?",
            "- Do not work it out. Which number sentence fits the story?",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Cs.",
            "",
            "CLICK 1 - the correct number sentence.",
            "CLICK 2 - the bar model: total, part given away, part left.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 1. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Use the",
            "stem: I chose ... because ... Then the class: Do you agree?",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        word_bar(sl, 1.00, 2.45, 5.20, 15, 8, 7, hide="b", a_label="spent",
                 b_label="left", whole_label="Ava had $15", size=22, h=0.56)
        textbox(sl, 6.80, 2.25, 5.70, 2.20,
                ["I know the total and one part.", "So I subtract:",
                 "$15 - $8 = $7."], size=22, bold=True, color=CHALK, space_after=6)
        rows = [("Joining two amounts?", "Add", ORANGE),
                ("Taking a part away, or finding the gap?", "Subtract", BLUE),
                ("Equal groups?", "Multiply", VA.TEAL)]
        for i, (q, a, colour) in enumerate(rows):
            y = 4.30 + i * 0.62
            textbox(sl, 1.00, y, 7.20, 0.52, q, size=21, color=BLACK,
                    anchor=MSO_ANCHOR.MIDDLE)
            band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 8.40, y, 2.60, 0.52)
            band.fill.solid()
            band.fill.fore_color.rgb = colour
            band.line.fill.background()
            textbox(sl, 8.40, y, 2.60, 0.52, a, size=20, bold=True, color=WHITE,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return reteach(
        prs, "Choose the Operation",
        "Ava had $15. She spent $8. How much is left?",
        draw,
        [
            "SAY:",
            "- Ava had 15 dollars. That is the total. She spent 8 - one part.",
            "- I know the total and one part, so I subtract. 15 take away 8 is 7.",
            "- Three questions to ask: joining? taking away? equal groups?",
            "",
            "DO:",
            "- Act it out with 15 counters.",
            "- Try next: Tom has $12. Jo has $9. How much altogether? Expect add, $21.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return alg_slide(
        prs, "We Do: The Can Drive", "turntalk",
        ["3", "6", "7"], ["2", "8", "5"], "+",
        [
            {"text": "Turn and tell: which move first? Join the two classes: add."},
            {"ring": 2, "ans": (2, "2"), "above": {1: "1"},
             "flag": "10 ones become 1 ten",
             "text": "I do the ones: 7 + 5 = 12. Write 2, rename 1 ten."},
            {"ring": 1, "text": "Boards: the tens, then the hundreds."},
            {"ans": [(1, "5"), (0, "6")], "above": {0: "1"},
             "flag": "10 tens become 1 hundred",
             "text": "1 + 6 + 8 = 15 tens: write 5, rename. 1 + 3 + 2 = 6."},
            {"text": "652 is less than 700. 652 + 48 = 700, so 48 short."},
        ],
        "No. 652 cans - 48 short.",
        [
            "SAY:",
            "- Two classes collected cans: 367 and 285. The goal is 700. Did they",
            "  reach it?",
            "- Turn and tell: which move first? Joining, so add.",
            "- I will do the ones. 7 and 5 is 12. Write 2, rename 1 ten.",
            "- Your turn: the tens, then the hundreds. Write it... chin it... show me.",
            "- Now answer the question. Is 652 enough? How many more are needed?",
            "  Write it... chin it... show me.",
            "",
            "DO:",
            "- Cold call after the last step: How do you know it is 48? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know they are ... short because ...",
            "",
            "CLICK 1 - choose the operation.",
            "CLICK 2 - the ones, done by the teacher.",
            "CLICK 3 - students work the tens and hundreds.",
            "CLICK 4 - the tens and hundreds answers.",
            "CLICK 5 - compare with the goal.",
            "CLICK 6 - the answer in words.",
            "",
            "TEACHER NOTES:",
            "The last step is mental: count on from 652 to 660 (8), then to 700 (40).",
            "The question is yes or no - the answer must say so.",
        ],
        prompt="Two classes collected 367 and 285 cans. The goal is 700. Did they "
               "reach it?",
        answer_size=22,
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "188"), ("B", "228"), ("C", "1848"), ("D", "44")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "B - 38 × 6 = 228",
                                      size=24, h=0.62)),
            capture(sl, lambda: mini_set_out(
                sl, 9.30, 3.40, ["", "3", "8"], ["", "", "6"], "×",
                above={1: "4"}, answer=["2", "2", "8"], scale=0.55)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["Estimate: 40 × 6 = 240. 228 is close.",
                            "The set-out proves it: 18 + 4 = 22 tens."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "38 × 6 = ?",
        "Estimate first, then set it out. Show me A, B, C or D.",
        draw,
        "Writing both products side by side",
        "Students who choose C work out 3 × 6 = 18 and 8 × 6 = 48, then write "
        "them next to each other. An estimate catches it: 40 × 6 is 240, so 1848 "
        "is far too big. A forgets to add the renamed 4 tens (18 tens, not 22); D "
        "adds 38 and 6.",
        [
            "SAY:",
            "- 38 times 6. Estimate first, then set it out.",
            "- Which answer is right? Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the set-out that confirms it.",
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
        A.round_line(sl, 1.30, 3.20, 5.20, 30, 40, 38, note="38 is closer to 40",
                     label_size=20)
        textbox(sl, 7.20, 2.30, 5.30, 2.20,
                ["40 × 6 = 240.", "So 38 × 6 is a bit less than 240."],
                size=22, bold=True, color=CHALK, space_after=8)
        textbox(sl, 1.00, 4.55, 11.40, 1.20,
                ["228 is a bit less than 240 - it fits.",
                 "1848 and 44 are nowhere near 240."],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 1.00, 6.05, 11.40, "Round, then estimate: 38 × 6 is about 240",
                        size=24, h=0.66)

    return reteach(
        prs, "Round to Estimate",
        "Round the 2-digit number to the nearest ten, then multiply.",
        draw,
        [
            "SAY:",
            "- 38 is between 30 and 40. It is closer to 40.",
            "- 40 times 6 is 4 tens times 6: 24 tens, 240.",
            "- So 38 times 6 is a bit less than 240. 228 makes sense.",
            "",
            "DO:",
            "- Try next on boards: estimate 52 x 4. Expect 50 x 4 = 200.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_money(sl, x, y, w, h):
    word_bar(sl, x + 0.05, y + 0.05, 1.85, 45, 18, 27, hide="b", size=12, h=0.30)
    textbox(sl, x + 2.02, y + 0.02, w - 2.02, h, ["Ava has $45.", "Spends $18.",
                                                  "$45 - $18 = $27"],
            size=12, bold=True, color=CHALK)


def _ex_choose(sl, x, y, w, h):
    mini_set_out(sl, x + 0.26, y - 0.04, ["5", "3", "2"], ["2", "7", "8"], "-",
                 above={2: "12", 1: "12", 0: "4"}, strikes=(0, 1),
                 answer=["2", "5", "4"], scale=0.27)
    textbox(sl, x + 1.50, y + 0.02, w - 1.50, h, ["532 sheep, 278 sold.",
                                                  "Sold: take away.",
                                                  "Estimate 250. Yes!"],
            size=12, bold=True, color=CHALK)


def _ex_two_step(sl, x, y, w, h):
    textbox(sl, x, y + 0.02, w, h, ["7 trays of 36 muffins. 189 sold.",
                                    "1: 36 × 7 = 252 baked.",
                                    "2: 252 - 189 = 63 left."],
            size=12, bold=True, color=CHALK)


PART = {"ex_h": 1.30, "q_size": 14, "a_size": 15, "a_dy": 0.46}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, join, take away, groups?", "Next, write the number sentence.",
                "Then, solve. Say what it means."],
         worked=_ex_money,
         questions=[("A book is $26. A game is $35. How much for both?",
                     "$26 + $35 = $61"),
                    ("You have $50. A ball is $27. How much change?",
                     "$50 - $27 = $23"),
                    ("4 friends each pay $12. How much in all?",
                     "4 × $12 = $48")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, choose: +, - or ×.", "Next, set it out in columns.",
                "Then, estimate to check."],
         worked=_ex_choose,
         questions=[("348 girls and 279 boys. How many students?",
                     "348 + 279 = 627"),
                    ("A plane has 425 seats. 186 are full. How many are empty?",
                     "425 - 186 = 239"),
                    ("6 boxes of 48 pencils. How many pencils?", "48 × 6 = 288")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, find the two steps.", "Next, solve each in columns.",
                "Then, answer the question asked."],
         worked=_ex_two_step,
         questions=[("A shop has 250 apples. It sells 128, then gets 75 more. "
                     "How many now?", "250 - 128 = 122,  122 + 75 = 197"),
                    ("5 tickets cost $17 each. Is $90 enough?",
                     "5 × $17 = $85. Yes, $5 change."),
                    ("Two 3-digit numbers add to 500. Find a pair.",
                     "Many answers, like 237 + 263")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Choose and Solve", YOU_DO_PARTS,
        top_line="Work in your grid book. Write the number sentence, then set it out.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- For every problem: choose the move, write the number sentence, set",
            "  it out, then estimate to check.",
            "- Part 3 has two steps, or more than one right answer.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose C in Hinge 1, or A or C in Hinge 2.",
            "- MAB and counters on the tables.",
            "- Print the Enabling Scaffold for anyone who needs the bars drawn.",
            "- Feedback names the step: You knew the total and one part, so you",
            "  subtracted - that is the right choice.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same order.",
            "Part 1: (a) $61  (b) $23  (c) $48.",
            "Part 2: (d) 627  (e) 239  (f) 288.",
            "Part 3: (g) 197  (h) yes, 85 dollars  (i) any pair of 3-digit numbers",
            "that add to 500, e.g. 237 + 263 or 150 + 350.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (g): students who add 128 and 75. Act out the story with them.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    fx, fy = x + 0.20, y + 1.25
    div_frame(sl, fx, fy, "4", ["9", "8"], headers=["T", "O"], size=30)
    div_rename(sl, fx, fy, 1, "1")
    div_quotient(sl, fx, fy, 0, "2", size=30)
    div_quotient(sl, fx, fy, 1, "4", size=30)
    div_remainder(sl, fx, fy, 2, "2", size=30)
    textbox(sl, x + 3.40, y + 0.05, w - 3.40, 2.80,
            ["9 tens ÷ 4:", "2 tens, 1 left.", "Rename: 18 ones.",
             "18 ÷ 4 = 4 r 2.", "", "98 ÷ 4 = 24 r 2.", "Read the story",
             "to decide about", "the 2."], size=13, bold=True, color=CHALK)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, choose: share or group? Divide.",
         "Next, divide in the bracket. Rename.",
         "Then, decide what the remainder means."],
        _ex_extension,
        [
            ("84 students go to camp. 6 fit in each cabin. How many cabins?",
             "84 ÷ 6 = 14 cabins"),
            ("A class has $85. Hats cost $4 each. How many hats can they buy? "
             "How much is left?",
             "85 ÷ 4 = 21 r 1. 21 hats, $1 left."),
            ("92 people go on a trip. A minibus holds 8. How many minibuses?",
             "92 ÷ 8 = 11 r 4. So 12 minibuses."),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- These problems need division - the inverse of times.",
            "- Look at the worked example: 9 tens shared by 4 is 2 tens with 1 left.",
            "  That ten is renamed as 10 ones: 18 ones. 18 shared by 4 is 4, and 2",
            "  are left over - the remainder.",
            "- When something is left over, read the story to decide what to do.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these problems on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 14 cabins. (k) 21 hats, 1 dollar left. (l) 12",
            "minibuses - the remainder means one more minibus.",
            "Level 5 descriptor VC2M5N07: interpret any remainder according to the",
            "context. The minibus problem adapts its own bus elaboration.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- (l) answered as 11 minibuses. Ask: where do the last 4 people sit?",
        ],
        blurb="Level 5: remainders",
        worked_heading="Worked example - divide, then decide",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Number: Choose the Column Method",
    header_notes=[
        "SAY:",
        "- This week we added, subtracted and multiplied in columns.",
        "- Today we choose which one a problem needs.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 4, Session 4 of 4: review and application. No new method.",
        "The I Do and hinges revisit the double rename in subtraction and adding",
        "the renamed tens in multiplication - the two moves that wobble most.",
        "Use the Session 3 exit ticket to choose who starts on Part 1.",
        "",
        "DECISION POINTS: Hinge 1 (choosing), Hinge 2 (reasonableness), Exit Ticket.",
    ],
    review_focus="Odd and Even Numbers",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value: odd and even.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval, then a Do Now on Sessions 2 and 3. About 5 minutes;",
        "the Do Now is optional if time is short.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Which Move?",
    launch_materials="Whiteboards and a partner for turn and tell",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your partner.",
        "",
        "DO:",
        "- Seat partners side by side for turn and tell.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 4)),
    intention="We are learning to choose the right column method to solve word "
              "problems.",
    criteria=["say if a problem needs adding, taking away or multiplying.",
              "write a number sentence and solve it in columns.",
              "estimate to check that my answer makes sense."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: real problems do not tell you the operation - you choose.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (choosing the operation, VC2M2N06), so it",
        "is in reach for everyone, whatever their calculating.",
    ],
    word_a="Estimate",
    word_b="Reasonable",
    mini_a=mini_estimate,
    mini_b=mini_reasonable,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_estimate,
    vocab_b=vocab_reasonable,
    explore_title="Choose the Column Method",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- The Practice sheet has the same problems as the first Your Turn",
        "  slide, with bars and columns drawn and room to work. Print it only if",
        "  your class needs paper. Click the link to open it.",
        "- Print the Enabling Scaffold before the lesson for students who need",
        "  the bars already drawn.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show your number sentence.",
    exit_questions=("A pack has 36 stickers. Mia buys 4 packs and uses 59. How "
                    "many are left?",
                    "Tom says 412 - 175 = 363. Estimate to check. Is he right?"),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1 has two steps. Question 2: estimate, then decide.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 4 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 36 x 4 = 144, 144 - 59 = 85 stickers. Tom is wrong: about",
        "400 - 200 = 200, so 363 is too big. He took smaller from bigger. It is 237.",
        "",
        "WATCH FOR:",
        "- Question 1 stopped at 144: the student did not answer the question",
        "  asked. Note them for next week's problem-solving warm-ups.",
        "",
        "SORT THE BOARDS for next week's Do Now and problem-solving warm-ups:",
        "- Both right: two-step and open problems.",
        "- Question 1 right only: two-step problems with a worked example.",
        "- Neither: re-teach the column moves with blocks first.",
    ],
    reflect_criteria=["I can choose add, take away or times.",
                      "I can write a number sentence and solve it in columns.",
                      "I can estimate to check my answer."],
    reflect_question="Turn and talk: which column move was trickiest this week? "
                     "What helps you most?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: which column move was trickiest this week?",
        "  What helps you most - the blocks, the estimate, or the four questions?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call three partners. Note the trickiest move for next week's",
        "  daily review.",
        "",
        "TEACHER NOTES:",
        "This is the week's reflection (VTLM 2.0 planning, monitoring and",
        "evaluating). Use the answers to choose next week's Do Now items.",
    ],
)
