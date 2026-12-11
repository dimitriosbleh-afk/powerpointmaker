"""
Session 4 - Algebra All Together: review and application (Year 3/4, Term 4
Week 3).

No new content. The explicit teaching revisits the moves students wobble on:
turning a story into a number sentence with a box (Sessions 1 and 3), and the
balance move with = (Session 2). The Your Turn is application - short worded
problems where students choose the operation, plus open questions with more
than one answer.

Floor: VC2M2A02 / A03 - facts to 20 and twos in the Part 1 stories. Ceiling:
VC2M5A01 / A02 - multi-step problems that chain x and / in the Extension.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, clock_face, digital_box,
    textbox,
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
# Daily Review - time to the minute
# ======================================================================================

def _clock(hour, minute):
    def draw(sl, x, y, w, h):
        r = min(h * 0.42, 1.25)
        clock_face(sl, x + w / 2.0, y + h * 0.47, r, hour, minute)
    return draw


def _digital(text):
    def draw(sl, x, y, w, h):
        digital_box(sl, x + 0.25, y + h * 0.30, w - 0.50, 1.00, text, size=40)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Time to the Minute",
        "Read each clock to the minute. Write the time on your whiteboard.",
        [
            {"q": "What time is it?", "a": "7:23, 23 past 7",
             "draw": _clock(7, 23)},
            {"q": "What time is it?", "a": "4:48, 12 to 5",
             "draw": _clock(4, 48)},
            {"q": "What time is it?", "a": "10:06, 6 past 10",
             "draw": _clock(10, 6)},
            {"q": "Say it in words", "a": "9 minutes to 3",
             "draw": _digital("2:51")},
        ],
        [
            "SAY:",
            "- Daily Review. Telling the time to the minute.",
            "- Short hand for the hour. Long hand for the minutes - count by fives,",
            "  then by ones.",
            "- Number 4 is digital. Say it as minutes past or minutes to.",
            "",
            "DO:",
            "- About 30 seconds per clock, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Past the half hour we can say minutes to the next hour: 4:48 is 12",
            "minutes to 5.",
            "",
            "WATCH FOR:",
            "- Number 2 read as 5:48. The hour hand is close to 5 but has not",
            "  reached it yet.",
        ],
        question_size=16,
        answer_size=15,
        columns=4,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Sessions 1 to 3",
        [
            {"q": "4 %s %s = 28" % (X, BOX), "a": "%s = 7" % BOX},
            {"q": "18 + 6 = 20 + %s" % BOX, "a": "%s = 4" % BOX},
        ],
        [
            "SAY:",
            "- Do Now. Two missing numbers from earlier this week.",
            "- Ask yourself the four questions. Boards up on three.",
            "",
            "TEACHER NOTES:",
            "Answers: 7 (28 divided by 4) and 4 (both sides are 24).",
            "Ask: which move did you use for each?",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
        ],
    )


# ======================================================================================
# Number Fluency - sequences of multiples of 6 and 7
# ======================================================================================

FLUENCY_FOCUS = "Number Sequences: Multiples of 6 and 7"

FLUENCY_MODEL = dict(
    title="I Do: Counting in Sevens",
    icon_name="teacher",
    prompt="Watch the ones digits. What do you notice?",
    items=[7, 14, 21, 28, 35, 42, 49, 56, 63, 70],
    step_text="+7",
    steps=[
        {"show": [0, 1], "flag": 1,
         "text": "7 + 7 is 14 ones. Rename 10 ones as 1 ten: 14."},
        {"show": [2, 3, 4, 5], "text": "Keep adding 7: 21, 28, 35, 42."},
        {"show": [6, 7, 8, 9], "text": "49, 56, 63, 70."},
    ],
    rule="Sevens go odd, even, odd, even. No ones digit repeats before 70.",
    note_lines=[
        "SAY:",
        "- Sevens today. Count with me.",
        "- 7, and 7 more is 14 ones. 10 ones become 1 ten. 14.",
        "- Keep going to 70.",
        "- Odd, even, odd, even. And every ones digit is different.",
        "",
        "DO:",
        "- Choral count each box as it appears.",
        "",
        "CLICK 1 - 7 and 14, with the rename.",
        "CLICK 2 - 21 to 42.",
        "CLICK 3 - 49 to 70.",
        "BEFORE CLICK 4 - boards: what do you notice about the ones "
        "digits?",
        "CLICK 4 - the pattern.",
        "",
        "TEACHER NOTES:",
        "Sevens have no short repeat, which is why they feel hard. The split",
        "from yesterday (7 is 2 and 5) is the back-up strategy.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Counting Back in Sixes",
    icon_name="whiteboard",
    items=[60, 54, None, 42, 36, None, 24, None, 12, 6],
    step_text="-6",
    prompt="Write the three missing numbers on your whiteboard.",
    steps=[
        {"fill": [(2, "48")], "flag": 2, "flag_text": "1 ten = 10 ones",
         "text": "54 - 6: 4 ones is not enough. Rename 1 ten. 14 - 6 = 8: 48."},
        {"fill": [(5, "30")], "text": "36 - 6 = 30."},
        {"fill": [(7, "18")], "flag": 7, "flag_text": "1 ten = 10 ones",
         "text": "24 - 6: rename 1 ten again. 14 - 6 = 8: 18."},
    ],
    rule="Counting back in 6s still lands on every multiple of 6.",
    note_lines=[
        "SAY:",
        "- Your turn. Count back in sixes and fill the red boxes.",
        "- Boards up when you have all three.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 48, 30 and 18.",
        "",
        "CLICK 1 - 48, and the rename.",
        "CLICK 2 - 30.",
        "CLICK 3 - 18, and the rename.",
        "CLICK 4 - the big idea.",
        "",
        "WATCH FOR:",
        "- Boards showing 52 instead of 48. That student took 4 from 6 instead",
        "  of renaming a ten.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Multiples of 6 and 7",
    worked=dict(
        items=[21, 28, 35, None, None],
        step_text="+7",
        answers={3: "42", 4: "49"},
        caption="21, 28, 35, 42, 49",
        hints=[
            "First, find the jump: 28 - 21 = 7.",
            "Next, add the jump to the last number.",
            "Then, check the jump is the same every time.",
        ],
    ),
    questions=[
        ("6, 12, 18, 24, __", "30"),
        ("14, 21, 28, __, __", "35, 42"),
        ("36, 42, __, __, 60", "48, 54"),
        ("70, 63, __, __, 42", "56, 49"),
        ("6s and 7s? 21, 42, 48", "42 (6 %s 7 = 42)" % X),
        ("Is 63 a multiple of 7?", "Yes: 7 %s 9 = 63" % X),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Number 5: which number is in both the sixes and the sevens?",
        "",
        "DO:",
        "- 6 to 8 minutes. Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "42 is the first number in both lists - 6 x 7. That links the fluency",
        "back to Session 3.",
    ],
)


# ======================================================================================
# Launch - which move?
# ======================================================================================

def launch(prs):
    def draw(sl):
        cards = AL.move_cards(sl, ["done", "done", "done"])
        return cards + [capture(sl, lambda: AL.self_question_strip(
            sl, 0.70, 5.85, 11.94))]

    return built(
        prs, "Which Move?", "materials", draw,
        [
            "SAY:",
            "- This week we learned three moves for finding a missing number.",
            "- A missing part: undo the adding by taking away.",
            "- A balance: make both sides the same.",
            "- A missing factor: undo the times by dividing.",
            "- Today you choose the move yourself, using our four questions.",
            "",
            "DO:",
            "- Ask students to name each move before you click.",
            "- Choral read the four questions on the last click.",
            "",
            "CLICK 1 - the missing part.",
            "CLICK 2 - the balance.",
            "CLICK 3 - the missing factor.",
            "CLICK 4 - the four questions we ask ourselves.",
            "",
            "TEACHER NOTES:",
            "The same organiser students have seen all week, now with every card",
            "done. Leave it up while students talk.",
        ],
        prompt="Three ways to find a missing number. Which one fits?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_sentence(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.05, top + 0.90, 4.10, 0.80, "%s - 35 = 48" % BOX, size=36,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE)


def _chips(sl, x, y, w, size=17, h=0.50, gap=0.12):
    for index, text in enumerate(("Use the inverse", "Balance both sides",
                                  "Split the array")):
        V.rule_banner(sl, x, y + index * (h + gap), w, text, size=size, h=h,
                      colour=(ORANGE, BLUE, GREEN)[index])


def mini_strategy(sl, cx, top, cw, ch):
    _chips(sl, cx - 1.60, top + 0.50, 3.20, size=16, h=0.46)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Number sentence. Numbers and symbols that tell a maths story.",
    "- Strategy. A way of solving a problem.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "",
    "TEACHER NOTES:",
    "Today students choose a strategy for each problem. Name the strategy",
    "aloud whenever a student uses one.",
]


def vocab_sentence(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x, y + 0.20, w, 0.80, "Sam gave away 35 stickers. He has "
                "48 left.", size=17, color=BLACK, align=PP_ALIGN.CENTER)
        textbox(sl, x, y + 1.15, w, 0.90, "%s - 35 = 48" % BOX, size=40,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x, y + 1.15, w, 0.90, "35, 48", size=40, bold=True,
                color=RED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return vocab_card(
        prs, "Number sentence",
        "A number sentence uses numbers and symbols to show a maths story.",
        ["The box is the start - the unknown.", "The symbols tell what happened."],
        ["Just numbers, no symbols.", "It does not tell the story."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A number sentence turns a story into numbers and symbols.",
            "- Sam gave away 35 and has 48 left. We do not know the start, so the",
            "  box goes first: box take away 35 equals 48.",
            "- The non-example has the numbers but no symbols. What happened?",
            "  We cannot tell.",
            "",
            "DO:",
            "- Ask a student to read the number sentence back as a story.",
            "",
            "TEACHER NOTES:",
            "Writing the number sentence first is the habit for today's Your Turn.",
        ],
    )


def vocab_strategy(prs):
    def example(sl, x, y, w, h):
        _chips(sl, x + 0.60, y + 0.25, w - 1.20, size=19, h=0.56, gap=0.20)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x, y + 0.80, w, 0.90, "27 + %s = 63?  %s = 50!" % (BOX, BOX),
                size=32, bold=True, color=RED, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)

    return vocab_card(
        prs, "Strategy",
        "A strategy is a way of solving a problem. It has steps you can check.",
        ["Three strategies from this week.", "Each one can be checked."],
        ["Writing any number in the box.", "No steps, no check."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A strategy is a way of solving a problem, with steps you can check.",
            "- Here are three from this week.",
            "- The non-example just writes a number. Is 27 + 50 = 63? No. A",
            "  check would have caught it.",
            "",
            "DO:",
            "- Ask: which strategy would you use to fix it? (the inverse: 36)",
            "",
            "TEACHER NOTES:",
            "Guess and check is a real strategy - but only with the check.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: big(sl, 0.95, 2.50, 5.40, "%s - 35 = 48" % BOX,
                                    size=32))
            + step_at(sl, 6.90, 2.45, 1,
                      "Find the unknown: the start. Write the number sentence."),
            capture(sl, lambda: AL.ppw_shapes(AL.ppw_bar(
                sl, 0.95, 3.40, 5.40, 83, 35, 48, hide="whole", h=0.56,
                size=22, a_label="gave away", b_label="left")))
            + step_at(sl, 6.90, 3.30, 2,
                      "The start is the whole. So add the parts."),
            capture(sl, lambda: big(sl, 0.95, 4.95, 5.40, "35 + 48 = 83",
                                    size=30, color=GREEN))
            + step_at(sl, 6.90, 4.15, 3, "35 + 48 = 83."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.95, 6.02, 5.40, "Sam started with 83.", size=24, h=0.66))
            + step_at(sl, 6.90, 5.00, 4, "Check: 83 - 35 = 48."),
        ]

    return built(
        prs, "From Story to Number Sentence", "teacher", draw,
        [
            "SAY:",
            "- Sam had some stickers. He gave away 35. Now he has 48.",
            "- What is unknown? The start. So the box goes first.",
            "- The start is the whole. Gave away and left are the parts.",
            "- A missing whole means add: 35 and 48 is 83.",
            "- Check with the inverse: 83 take away 35 is 48.",
            "",
            "DO:",
            "- Think aloud each choice: what is unknown, part or whole, which",
            "  operation.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Where is the box? At the start. What do I know? 35 given away, 48 left.",
            "- Part or whole? The start is the whole. What undoes taking away? Adding.",
            "- Check it: 83 - 35 = 48.",
            "",
            "CLICK 1 - the number sentence.",
            "CLICK 2 - the bar.",
            "CLICK 3 - adding the parts.",
            "CLICK 4 - the answer and the check.",
            "",
            "TEACHER NOTES:",
            "This is the Session 1 move in a story. Many students took away on",
            "Monday's exit ticket - this is the re-run.",
        ],
        prompt="Sam had some stickers. He gave away 35. He has 48 left. How many "
               "did he start with?",
        prompt_size=19,
    )


def i_do_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: AL.balance_shapes(AL.balance(
                sl, 3.55, 2.30, 5.30, "36 + 27", "35 + %s" % BOX, size=30)))
            + step_at(sl, 6.90, 2.30, 1, "Both sides must be the same."),
            capture(sl, lambda: [
                textbox(sl, 0.90, 4.55, 2.20, 0.46, "36 -> 35", size=22,
                        bold=True, color=RED, align=PP_ALIGN.CENTER),
                textbox(sl, 4.00, 4.55, 2.20, 0.46, "1 less", size=22,
                        bold=True, color=RED, align=PP_ALIGN.CENTER)])
            + step_at(sl, 6.90, 3.15, 2, "Compare: 36 to 35 is 1 less."),
            capture(sl, lambda: big(sl, 0.90, 5.15, 5.40, "%s = 28" % BOX,
                                    size=32, color=GREEN))
            + step_at(sl, 6.90, 4.00, 3, "So the box is 1 more than 27: 28."),
            capture(sl, lambda: V.answer_banner(
                sl, 0.90, 6.05, 5.40, "36 + 27 = 63 and 35 + 28 = 63", size=21,
                h=0.66))
            + step_at(sl, 6.90, 4.85, 4, "Check: both sides are 63."),
        ]

    return built(
        prs, "Choose the Strategy: Balance", "teacher", draw,
        [
            "SAY:",
            "- 36 plus 27 is the same as 35 plus a box.",
            "- I could add 36 and 27 first. But I notice 35 is 1 less than 36.",
            "- To keep the balance, the box must be 1 more than 27. 28.",
            "- Check: 63 and 63.",
            "",
            "DO:",
            "- Ask: which strategy did I choose, and why was it quicker?",
            "",
            "CLICK 1 - the balance.",
            "CLICK 2 - comparing 36 and 35.",
            "CLICK 3 - the box.",
            "CLICK 4 - the check.",
            "",
            "TEACHER NOTES:",
            "This is the Session 2 move. Students who still add both sides are",
            "correct, just slower - praise the check, then show the compare.",
        ],
        prompt="36 + 27 = 35 + %s. Which strategy is quickest?" % BOX,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "32 - 4 = %s" % BOX), ("B", "4 %s 32 = %s" % (X, BOX)),
               ("C", "32 %s 4 = %s" % (DIV, BOX)), ("D", "32 + 4 = %s" % BOX)]

    def draw(sl):
        centres = AL.option_grid(sl, options, y=2.15, h=0.74, size=28)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[2][0], centres[2][1], 6.00,
                                         0.98)]
                    + V.answer_banner(sl, 0.80, 4.02, 4.60,
                                      "C - 32 %s 4 = 8" % DIV, size=26, h=0.64)),
            capture(sl, lambda: AL.array(sl, 5.80, 4.00, 4, 8, dot=0.20,
                                         gap=0.07)
                    + [textbox(sl, 8.20, 4.05, 4.20, 1.00,
                               ["4 friends, 8 cards each.",
                                "Check: 4 %s 8 = 32." % X],
                               size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which number sentence matches?",
        "Tom shares 32 cards equally between 4 friends. How many each?",
        draw,
        "Sharing means take away",
        "Students who choose A hear \"shares\" and take away 4. But sharing "
        "equally means splitting 32 into 4 equal groups. That is division: "
        "32 / 4 = 8, and 4 x 8 = 32 checks it.",
        [
            "SAY:",
            "- Tom shares 32 cards equally between 4 friends. How many each?",
            "- Which number sentence matches the story?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the array: 4 rows of 8.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 1. Thumbs up, "
            "sideways or down.",
            "COLD CALL: ask a non-volunteer who chose the right letter: "
            "How do you know? Then the class: Do you agree? Add one "
            "thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        AL.array(sl, 1.00, 2.50, 2, 6, dot=0.50, gap=0.18)
        textbox(sl, 6.60, 2.35, 5.80, 2.00,
                ["Deal one each until they are gone.", "Each friend gets 6.",
                 "12 %s 2 = 6. Check: 2 %s 6 = 12." % (DIV, X)],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 4.90, 11.40,
                        "Sharing equally is dividing.", size=24, h=0.66)

    return reteach(
        prs, "Sharing is Dividing",
        "12 counters shared equally by 2 friends.",
        draw,
        [
            "SAY:",
            "- 12 counters, 2 friends. Deal them out: one for you, one for you.",
            "- Each friend gets 6. Nothing was taken away - it was shared.",
            "- 12 divided by 2 is 6. Check: 2 times 6 is 12.",
            "",
            "DO:",
            "- Deal 12 real counters to two students at the front.",
            "- Try next: 10 shared by 2 is 5.",
        ],
    )


# ======================================================================================
# We Do - open-ended
# ======================================================================================

def we_do(prs):
    def draw(sl):
        def line(y, text, answer):
            return capture(sl, lambda: [
                big(sl, 0.95, y, 3.60, text, size=28),
                big(sl, 4.45, y, 2.10, answer, size=26, color=GREEN)])

        return [
            line(2.45, "30 - %s = 24" % BOX, "%s = 6" % BOX)
            + step_at(sl, 6.90, 2.40, 1, "Take-away: 30 - 6 = 24."),
            line(3.35, "4 %s %s = 24" % (X, BOX), "%s = 6" % BOX)
            + step_at(sl, 6.90, 3.25, 2, "Times: 4 %s 6 = 24." % X),
            line(4.25, "20 + 4 = %s + 5" % BOX, "%s = 19" % BOX)
            + step_at(sl, 6.90, 4.10, 3, "Balance: 20 + 4 = 19 + 5."),
            capture(sl, lambda: V.rule_banner(
                sl, 0.95, 5.60, 11.45,
                "Many right answers. Check each one with the inverse.", size=21,
                h=0.66)),
        ]

    return built(
        prs, "We Do: Make 24", "turntalk", draw,
        [
            "SAY:",
            "- Open question. The answer is 24. Write a number sentence with a",
            "  box, where something makes 24.",
            "- Turn and talk: can you make one with take away?",
            "- 30 take away a box is 24. The box is 6.",
            "- Turn and talk: one with times? One that balances?",
            "",
            "DO:",
            "- Pairs: partner A writes a sentence with a box for 24, partner B",
            "  checks it with the inverse, then swap. Each click shows one model.",
            "- COLD CALL: ask a non-volunteer pair to read theirs and say how they",
            "  checked it.",
            "",
            "CLICK 1 - a take-away sentence.",
            "CLICK 2 - a times sentence.",
            "CLICK 3 - a balance sentence.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Any correct sentence counts. Push for one of each kind so students",
            "practise all three moves.",
        ],
        prompt="With a partner: one writes a number sentence with a box that makes "
               "24. The other checks it with the inverse.",
        prompt_size=18,
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "6 %s 7" % X), ("B", "42 %s 1" % DIV),
               ("C", "7 %s 3 + 7 %s 3" % (X, X)), ("D", "7 + 6")]

    def draw(sl):
        centres = AL.option_grid(sl, options, y=2.15, h=0.74, size=28)
        return [
            capture(sl, lambda: [AL.ring(sl, centres[3][0], centres[3][1], 6.00,
                                         0.98)]
                    + V.answer_banner(sl, 0.80, 4.02, 4.60, "D - 7 + 6 = 13",
                                      size=26, h=0.64)),
            capture(sl, lambda: AL.array(sl, 5.80, 3.98, 7, 6, dot=0.13,
                                         gap=0.04, split=3, split_gap=0.12)
                    + [textbox(sl, 7.20, 4.05, 5.20, 1.00,
                               ["C is 7 rows of 3, twice:",
                                "21 + 21 = 42. It is equal."],
                               size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which does NOT equal 7 %s 6?" % X,
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Splitting changes the answer",
        "Students who choose C think splitting 6 into 3 and 3 changes the "
        "answer. The array shows 7 rows of 6 is 7 rows of 3, twice: "
        "21 + 21 = 42. D is the one that changed - it adds instead of "
        "multiplying.",
        [
            "SAY:",
            "- 7 times 6 is 42. Which one of these is NOT 42?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the split array.",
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
        ],
    )


def reteach_2(prs):
    def draw(sl):
        AL.array(sl, 1.00, 2.35, 3, 4, dot=0.38, gap=0.12)
        AL.array(sl, 1.00, 3.92, 3, 4, dot=0.38, gap=0.12, colour=BLUE)
        textbox(sl, 4.00, 2.35, 8.40, 2.60,
                ["3 rows of 4 is 12.", "Another 3 rows of 4 is 12 more.",
                 "6 rows of 4 is double: 24.",
                 "So 6 %s 4 = 24." % X],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 4.00, 5.25, 8.40,
                        "Double a fact you know to find a new one.", size=22,
                        h=0.66)

    return reteach(
        prs, "Double to Find More Facts",
        "3 %s 4 = 12. Double it: 6 %s 4 = 24." % (X, X),
        draw,
        [
            "SAY:",
            "- 3 rows of 4 is 12. Add another 3 rows of 4.",
            "- That is double: 12 and 12 is 24.",
            "- So 6 rows of 4 is 24. Doubling found a new fact.",
            "",
            "DO:",
            "- Build 3 rows of 4 counters, then a second set in another colour.",
            "- Try next: 2 x 5 = 10, so 4 x 5 is double 10.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_story(sl, x, y, w, h):
    textbox(sl, x, y - 0.02, w, 0.30, "9 shells. Find more. Now 15.", size=14,
            bold=True, color=BLACK, align=PP_ALIGN.CENTER, wrap=False)
    AL.ppw_bar(sl, x + 0.20, y + 0.28, w - 0.40, 15, 9, 6, hide="b", h=0.24,
               gap=0.03, size=13)
    textbox(sl, x, y + 0.80, w, 0.30, "9 + %s = 15, so %s = 6" % (BOX, BOX),
            size=15, bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


def _ex_choose(sl, x, y, w, h):
    textbox(sl, x, y - 0.02, w, 0.30, "Spent $45. $38 left. Start?", size=14,
            bold=True, color=BLACK, align=PP_ALIGN.CENTER, wrap=False)
    AL.ppw_bar(sl, x + 0.20, y + 0.28, w - 0.40, 83, 45, 38, hide="whole",
               h=0.24, gap=0.03, size=13)
    textbox(sl, x, y + 0.80, w, 0.30, "%s - 45 = 38:  45 + 38 = 83" % BOX,
            size=15, bold=True, color=GREEN, align=PP_ALIGN.CENTER, wrap=False)


def _ex_balance(sl, x, y, w, h):
    AL.equal_bars(sl, x + 0.20, y, w - 1.00,
                  [(18, 7, "18", "7"), (20, 5, "20", BOX)],
                  h=0.32, gap=0.06, total="25")
    textbox(sl, x, y + 0.80, w, 0.32, "Kai says %s = 25. Find his mistake." % BOX,
            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER, wrap=False)


YOU_DO_PARTS = [
    {"tier": "mild", "label": "Part 1",
     "steps": ["First, read the story.", "Next, write it with a box.",
               "Then, solve and check."],
     "worked": _ex_story, "q_size": 14, "a_size": 14, "a_dy": 0.27,
     "questions": [("8 birds. More come. Now 13.",
                    "8 + %s = 13, so %s = 5" % (BOX, BOX)),
                   ("14 apples shared by 2.", "14 %s 2 = 7 each" % DIV),
                   ("Some cards. Give 6 away. 9 left.",
                    "%s - 6 = 9, so %s = 15" % (BOX, BOX))]},
    {"tier": "warm", "label": "Part 2",
     "steps": ["First, find the box.", "Next, choose + - %s or %s." % (X, DIV),
               "Then, check it."],
     "worked": _ex_choose, "q_size": 14, "a_size": 14, "a_dy": 0.27,
     "questions": [("96 pages. Read 58. Left?",
                    "58 + %s = 96, so %s = 38" % (BOX, BOX)),
                   ("42 pens, 6 boxes. Each box?",
                    "6 %s %s = 42, so %s = 7" % (X, BOX, BOX)),
                   ("72 seats, rows of 9. Rows?",
                    "%s %s 9 = 72, so %s = 8" % (BOX, X, BOX))]},
    {"tier": "warm", "label": "Part 3",
     "steps": ["First, work out one side.", "Next, make the other side match.",
               "Then, check both sides."],
     "worked": _ex_balance,
     "questions": [("35 + 16 = 36 + %s" % BOX, "%s = 15" % BOX),
                   ("72 - 25 = %s - 20" % BOX, "%s = 67" % BOX),
                   ("40 = %s + %s. Find two ways." % (BOX, BOX),
                    "Like 25 + 15, or 30 + 10")]},
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Choose the Strategy", YOU_DO_PARTS,
        top_line="Work in your grid book. Start with Part 1. Choose your model: bar, balance or array.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- For every story: write the number sentence with a box first.",
            "- Then choose how to undo it, and check.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides.",
            "- Counters and cubes on the tables.",
            "- Print the Enabling Scaffold for anyone who needs the bars drawn.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same",
            "order. Reveal each answer when most of the room has it.",
            "Part 1: (a) 5  (b) 7 each  (c) 15.",
            "Part 2: (d) 38  (e) 7  (f) 8.",
            "Part 3: (g) 15  (h) 67  (i) any two numbers that make 40.",
            "The Part 3 example has a mistake on purpose: Kai wrote the total, 25,",
            "not the missing part. Both sides are 25, so the box is 5.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (h) answered as 27. Those students took away; the box is the",
            "  start of a take-away, so 47 + 20 = 67.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.80, "3 packs of 8 pencils are shared by 4 kids. "
            "How many each?", size=17, bold=True, color=BLACK)
    AL.array(sl, x + 0.10, y + 0.92, 3, 8, dot=0.20, gap=0.07)
    AL.fact_lines(sl, x + 2.40, y + 0.86, w - 2.40,
                  ["1:  3 %s 8 = 24" % X, "2:  24 %s 4 = 6" % DIV], size=19,
                  gap=0.40)
    textbox(sl, x, y + 1.86, w, 0.40, "Check: 4 %s 6 = 24" % X, size=16,
            bold=True, color=CHALK)
    textbox(sl, x, y + 2.26, w, 0.46, "6 pencils each", size=24, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, find what each step asks.", "Next, solve one step at a time.",
         "Then, check with the inverse."],
        _ex_extension,
        [
            ("5 bags of 12 apples. 15 are eaten. The rest go equally into 9 "
             "bowls. How many in each bowl?",
             "5 %s 12 = 60.  60 - 15 = 45.  45 %s 9 = 5." % (X, DIV)),
            ("4 %s 6 = %s %s 3" % (X, BOX, X),
             "%s = 8, because 8 %s 3 = 24" % (BOX, X)),
            ("The answer is 36. Write a %s and a %s sentence, each with a box."
             % (X, DIV),
             "Like 4 %s %s = 36 (9) and 72 %s %s = 36 (2)" % (X, BOX, DIV, BOX)),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- These have more than one step. Solve one step at a time.",
            "- The example shows two steps: times, then divide.",
            "",
            "DO:",
            "- Print the Extension sheet for anyone who wants more room.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 5 in each bowl. (k) 8. (l) any correct pair,",
            "such as 4 x box = 36 (9) and 72 divided by box = 36 (2).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (j), students who stop at 60 or 45. Ask: what does the last",
            "  sentence want?",
        ],
        blurb="Level 5: more than one step",
        q_size=17,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Algebra All Together: Choose the Strategy",
    header_notes=[
        "SAY:",
        "- This week we found missing numbers three ways.",
        "- Today you choose the way for each problem.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 3, Session 4 of 4: review and application. No new content.",
        "Use Session 1 to 3 exit tickets to pick who needs the re-teach slides.",
        "",
        "PRIOR KNOWLEDGE: Sessions 1 to 3. Use their exit tickets to group",
        "students for the re-teach slides today.",
    ],
    review_focus="Tell Time to the Minute",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Time.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier in the term. Keep it brisk.",
    ],
    reviews=[daily_review, do_now_slide],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Which Move?",
    launch_materials="Cubes and counters on every table",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your memory of this week.",
        "",
        "DO:",
        "- Put cubes and counters on every table before the lesson.",
    ],
    launch=launch,
    intention="We are learning to choose a strategy to find missing numbers in "
              "problems.",
    criteria=["I can write a story as a number sentence with a box.",
              "I can choose to add, take away, times or divide.",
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
        "The first criterion works with facts to 20, so it is in reach for",
        "everyone. The second is the choice. The third is the habit.",
    ],
    word_a="Number sentence",
    word_b="Strategy",
    mini_a=mini_sentence,
    mini_b=mini_strategy,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_sentence,
    vocab_b=vocab_strategy,
    explore_title="Algebra All Together",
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
    exit_questions=("Kim had some stickers. She got 25 more. Now she has 61. "
                    "How many at the start?",
                    "Write a number sentence with a box, where the box is 8."),
    exit_blanks=["Number sentence: ____", "Answer: ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Write the number sentence first for question 1.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: box + 25 = 61, so the box is 36. Question 2 is open - any",
        "true sentence where the box is 8, such as 3 x box = 24.",
        "",
        "WATCH FOR:",
        "- Question 1 answered as 86. Those students added; the start is a part",
        "  here, so 61 - 25.",
    ],
    reflect_criteria=["I can write a story as a number sentence.",
                      "I can choose how to undo it.",
                      "I can check my answer with the inverse."],
    reflect_question="Turn and talk: which strategy do you use most? Say: I use "
                     "___ because ___.",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner which strategy you use most, and why.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "End of the algebra week. Note students who still read = as the answer",
        "comes next; it will come back in every equation unit.",
    ],
)
