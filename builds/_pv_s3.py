"""
Session 3 - Odd and Even Numbers (Year 3/4, Term 4 Week 2).

Core descriptor: VC2M3N01 - identify, explain and use the properties of odd and
even numbers.

This sits in the middle of a place-value week on purpose. Odd and even is a
place-value fact: only the ones digit decides, no matter how big the number is.
It is also the lightest of the core descriptors, so it gives the class a
breather between reading numbers past 10 000 and stepping right of the decimal
point tomorrow.

Floor: VC2M2N01 - working with numbers to 1000 using materials.
Ceiling: VC2M5N01 - odd and even is a whole-number idea, so the Spicy set both
generalises it and tests its edge against decimals.
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, add_shape, capture, textbox,
)
import _pv_vis as V
import _mass_vis as M
from _pv_common import (
    built, hinge, reteach, review_slide, vocab_card, you_do_slide,
)

THTO = ["Th", "H", "T", "O"]


# ======================================================================================
# Daily Review - reading a thermometer to the nearest marking
# ======================================================================================

def _thermo(value, lo, hi, major, minor):
    def draw(sl, x, y, w, h):
        M.thermometer(sl, x + w * 0.30, y + 0.28, h - 0.75, lo, hi, major,
                      minor=minor, value=value, w=0.34, unit=None, label_size=12)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Reading a Thermometer",
        "Find the labelled marks first, then work out what one small space is "
        "worth. Read to the nearest marking.",
        [
            {"q": "Read it", "a": "16 degrees C", "draw": _thermo(16, 0, 40, 10, 2)},
            {"q": "Read it", "a": "28 degrees C", "draw": _thermo(28, 0, 40, 10, 2)},
            {"q": "Read it", "a": "15 degrees C", "draw": _thermo(15, 0, 30, 10, 5)},
            {"q": "Read it", "a": "45 degrees C", "draw": _thermo(45, 0, 50, 10, 5)},
        ],
        [
            "SAY:",
            "- Daily Review. Reading a thermometer to the nearest marking.",
            "- Find the labelled numbers first. What is the gap between them?",
            "- Now count the small spaces. How much is each one worth?",
            "- Whiteboards up with the temperature and the unit.",
            "",
            "DO:",
            "- Do number 1 together out loud, then let them work 2, 3 and 4.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Numbers 1 and 2 have 5 small spaces between labelled marks, so each",
            "one is worth 2 degrees. Numbers 3 and 4 have 2 small spaces, so each",
            "one is worth 5 degrees.",
            "",
            "WATCH FOR:",
            "- Students counting spaces as 1 each. Point back at the labels.",
        ],
        question_size=19,
        answer_size=20,
        columns=4,
    )


# ======================================================================================
# Number Fluency - subtraction, four digits, renaming across a zero
# ======================================================================================

FLUENCY_FOCUS = "Subtraction: Renaming Across a Zero"

FLUENCY_MODEL = dict(
    title="I Do: 5006 - 2438",
    icon_name="teacher",
    headers=THTO,
    top=["5", "0", "0", "6"],
    bottom=["2", "4", "3", "8"],
    steps=[
        {"ring": 3,
         "text": "Ones: 6 take away 8 is not enough. Look left - the tens are "
                 "zero, and so are the hundreds."},
        {"above": {0: "4", 1: "10"}, "strike": [0],
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "Go left until there is something to take. 5 thousands "
                 "becomes 4 thousands and 10 hundreds."},
        {"above": {1: (1, "9"), 2: "10"}, "astrike": [(1, 0)],
         "flag": "Rename: 1 hundred becomes 10 tens.",
         "text": "Now bring one hundred across. 10 hundreds becomes 9 "
                 "hundreds and 10 tens."},
        {"above": {2: (1, "9"), 3: "16"}, "astrike": [(2, 0)], "strike": [3],
         "text": "And one ten across. 10 tens becomes 9 tens and 16 ones."},
        {"ans": [(3, "8"), (2, "6"), (1, "5"), (0, "2")],
         "text": "Now every column can be subtracted: 16-8, 9-3, 9-4, 4-2."},
    ],
    answer="5006 - 2438 = 2568",
    check="Check: 2568 + 2438 = 5006.",
    note_lines=[
        "SAY:",
        "- This one has zeros in the middle. Watch what we do.",
        "- Ones: 6 take away 8. Not enough. Look at the tens - zero.",
        "- Look at the hundreds - also zero. So we go all the way to the",
        "  thousands.",
        "- One thousand becomes ten hundreds. Then one hundred becomes ten tens.",
        "- Then one ten becomes ten ones. Now every column has enough.",
        "",
        "DO:",
        "- Cross out and rewrite at every step. The board gets busy - that is",
        "  what the paper looks like too.",
        "",
        "CLICK 1 - the problem in the ones column.",
        "CLICK 2 - renaming a thousand.",
        "CLICK 3 - renaming a hundred.",
        "CLICK 4 - renaming a ten.",
        "CLICK 5 - subtracting every column.",
        "CLICK 6 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "This is the hardest fluency of the week. Say the chain out loud every",
        "time: thousand to hundreds, hundred to tens, ten to ones.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 7004 - 3216",
    icon_name="whiteboard",
    headers=THTO,
    top=["7", "0", "0", "4"],
    bottom=["3", "2", "1", "6"],
    steps=[
        {"ring": 3,
         "text": "Ones: 4 take away 6 is not enough, and both columns to the "
                 "left are zero."},
        {"above": {0: "6", 1: "10"}, "strike": [0],
         "flag": "Rename: 1 thousand becomes 10 hundreds.",
         "text": "7 thousands becomes 6 thousands and 10 hundreds."},
        {"above": {1: (1, "9"), 2: "10"}, "astrike": [(1, 0)],
         "flag": "Rename: 1 hundred becomes 10 tens.",
         "text": "10 hundreds becomes 9 hundreds and 10 tens."},
        {"above": {2: (1, "9"), 3: "14"}, "astrike": [(2, 0)], "strike": [3],
         "text": "10 tens becomes 9 tens and 14 ones."},
        {"ans": [(3, "8"), (2, "8"), (1, "7"), (0, "3")],
         "text": "Now subtract every column: 14-6, 9-1, 9-2, 6-3."},
    ],
    answer="7004 - 3216 = 3788",
    check="Check: 3788 + 3216 = 7004.",
    note_lines=[
        "SAY:",
        "- Your turn. Same chain as mine.",
        "- Start in the ones. If both columns to the left are zero, keep going.",
        "- Show every crossing out. Boards up when you have all four columns.",
        "",
        "DO:",
        "- 3 minutes. This one is slower - give them the time.",
        "",
        "CLICK 1 - the problem in the ones column.",
        "CLICK 2 - renaming a thousand.",
        "CLICK 3 - renaming a hundred.",
        "CLICK 4 - renaming a ten.",
        "CLICK 5 - subtracting every column.",
        "CLICK 6 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Boards that renamed once and stopped. The chain has to run all the",
        "  way back to the ones column before anything is subtracted.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Renaming Across a Zero",
    worked=dict(
        headers=THTO,
        top=["6", "0", "0", "3"],
        bottom=["2", "7", "4", "5"],
        answer=["3", "2", "5", "8"],
        above={0: "5", 1: (1, "9"), 2: (1, "9"), 3: "13"},
        strikes=(0, 3),
        caption="6003 - 2745 = 3258",
        hints=[
            "If the column to the left is zero, keep going left.",
            "Then bring the renaming back, one column at a time.",
            "Check by adding your answer to the second number.",
        ],
    ),
    questions=[
        ("300 - 148", "152"),
        ("402 - 167", "235"),
        ("5003 - 2718", "2285"),
        ("7040 - 3625", "3415"),
        ("8006 - 4359", "3647"),
        ("6000 - 2847", "3153"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Every one of these has a zero in the way.",
        "- Number 1 is three digits to start you off.",
        "- If the column to the left is zero, keep going left until it is not.",
        "",
        "DO:",
        "- 10 minutes. This set is slower than usual - do not rush it.",
        "- Reveal the answers one at a time and have students mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Number 6 is the hardest: three zeros in a row. A student who gets 1 to",
        "5 out has met the standard for this week.",
    ],
    footer="Show every rename, one column at a time.",
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.odd_even_card(sl, 1.60, 2.20, 4.10, 3.00, 24,
                                                True, title="24 counters")),
            capture(sl, lambda: V.odd_even_card(sl, 7.60, 2.20, 4.10, 3.00, 25,
                                                False, title="25 counters")),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 5.50, 10.10,
                "Share into twos. Nothing left over means EVEN.", size=22,
                h=0.70)),
        ]

    return built(
        prs, "Can You Share Them Evenly?", "materials", draw,
        [
            "SAY:",
            "- Twenty-four counters. Share them into pairs. Any left over?",
            "- No. Every counter has a partner.",
            "- Now twenty-five. Share those into pairs. What happens?",
            "- One is left on its own. It has no partner.",
            "",
            "DO:",
            "- Hand out counters, about 25 per pair, and do this for real first.",
            "- Ask two pairs to report before you click each card on.",
            "",
            "CLICK 1 - 24 counters, all paired.",
            "CLICK 2 - 25 counters, one left over.",
            "CLICK 3 - the rule.",
            "",
            "TEACHER NOTES:",
            "Some of you may remember odd and even from earlier years. Doing it",
            "with real counters first is what makes the rule stick.",
        ],
        prompt="Share the counters into twos. Is there anything left over?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_even(sl, cx, top, cw, ch):
    parts = V.pair_dots(sl, cx - 1.40, top + 0.60, 8, dot=0.26, per_row=3)


def mini_odd(sl, cx, top, cw, ch):
    parts = V.pair_dots(sl, cx - 1.40, top + 0.60, 7, dot=0.26, per_row=3)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Even. Every counter has a partner, with none left over.",
    "- Odd. One counter is left on its own.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Point at the lonely red counter in the odd picture.",
    "",
    "TEACHER NOTES:",
    "The pictures are the definition. Keep them on screen while students say",
    "the words.",
]


def vocab_even(prs):
    def example(sl, x, y, w, h):
        V.pair_dots(sl, x + 0.60, y + 0.24, 12, dot=0.30, per_row=3)
        V.digit_strip(sl, x + 0.20, y + 1.90, ["0", "2", "4", "6", "8"],
                      "Ends in", GREEN, w=4.90, h=0.60, size=22)

    def nonexample(sl, x, y, w, h):
        V.pair_dots(sl, x + 0.60, y + 0.24, 11, dot=0.30, per_row=3)
        textbox(sl, x + 0.20, y + 1.94, 4.90, 0.50,
                "One counter has no partner, so 11 is not even.", size=16,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Even",
        "An even number can be shared into twos with nothing left over. Even "
        "numbers end in 0, 2, 4, 6 or 8.",
        ["Twelve counters make six pairs, with none left over.",
         "The ones digit is 2, which is on the even list."],
        ["Eleven counters make five pairs and one on its own.",
         "That leftover is what makes it odd, not even."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An even number shares into twos with nothing left over.",
            "- Count the pairs in the example. Six pairs, nothing left.",
            "- Even numbers end in 0, 2, 4, 6 or 8. Read the strip with me.",
            "- Now the non-example. What is left over there?",
            "",
            "DO:",
            "- Share 12 counters into pairs, then 11, in front of the class.",
            "",
            "TEACHER NOTES:",
            "Only the ones digit decides. Say that now - it is the whole of the",
            "second I Do.",
        ],
    )


def vocab_odd(prs):
    def example(sl, x, y, w, h):
        V.pair_dots(sl, x + 0.60, y + 0.24, 9, dot=0.30, per_row=3)
        V.digit_strip(sl, x + 0.20, y + 1.90, ["1", "3", "5", "7", "9"],
                      "Ends in", RED, w=4.90, h=0.60, size=22)

    def nonexample(sl, x, y, w, h):
        V.pair_dots(sl, x + 0.60, y + 0.24, 10, dot=0.30, per_row=3)
        textbox(sl, x + 0.20, y + 1.94, 4.90, 0.50,
                "Ten shares into five pairs with none left, so 10 is even.",
                size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Odd",
        "An odd number cannot be shared into twos - there is always one left "
        "over. Odd numbers end in 1, 3, 5, 7 or 9.",
        ["Nine counters make four pairs and one left on its own.",
         "The ones digit is 9, which is on the odd list."],
        ["Ten counters make five pairs with nothing left over.",
         "Nothing is left over, so 10 is even, not odd."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An odd number always has one left over when you share into twos.",
            "- Count the pairs. Four pairs, and one on its own.",
            "- Odd numbers end in 1, 3, 5, 7 or 9. Read the strip with me.",
            "- Now the non-example. Is anything left over there?",
            "",
            "DO:",
            "- Share 9 counters into pairs, then 10, in front of the class.",
            "",
            "TEACHER NOTES:",
            "Odd and even are opposites - every whole number is one or the",
            "other, and never both.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        cards = [(6, True), (7, False), (10, True), (13, False)]
        steps = []
        for index, (number, is_even) in enumerate(cards):
            steps.append(capture(sl, lambda index=index, number=number,
                                 is_even=is_even: V.odd_even_card(
                sl, 0.80 + index * 3.05, 2.15, 2.85, 2.95, number, is_even)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.42, 10.10,
            "Nothing left over means even. One left over means odd.", size=21,
            h=0.66)))
        return steps

    return built(
        prs, "Sharing Into Twos", "teacher", draw,
        [
            "SAY:",
            "- Six counters. Share them into pairs. Three pairs, nothing left.",
            "- Six is even.",
            "- Seven. Three pairs and one on its own. Seven is odd.",
            "- Ten. Thirteen. Say the answer with me each time.",
            "",
            "DO:",
            "- Share real counters alongside each card.",
            "- Choral answer before each reveal.",
            "",
            "CLICK 1 - six counters.",
            "CLICK 2 - seven counters.",
            "CLICK 3 - ten counters.",
            "CLICK 4 - thirteen counters.",
            "CLICK 5 - the rule.",
            "",
            "TEACHER NOTES:",
            "Keep the sharing physical for the whole of this slide. The digit",
            "rule comes next, and it only makes sense on top of this.",
        ],
        prompt="Share each set into twos. Is there anything left over?",
    )


def i_do_2(prs):
    def draw(sl):
        def ones_digit():
            parts = V.numeral(sl, 1.30, 4.20, "4736", headers=THTO, size=34)
            return (parts["digits"] + parts["labels"]
                    + [V.ring(sl, parts["xs"][3] + parts["digit_w"] / 2.0,
                              4.54, 0.52, 0.80),
                       textbox(sl, 0.90, 5.42, 5.60, 0.44,
                               "Only the ones digit decides. 4736 is even.",
                               size=18, bold=True, color=GREEN,
                               align=PP_ALIGN.CENTER)])

        return [
            capture(sl, lambda: V.digit_strip(
                sl, 0.90, 2.20, ["0", "2", "4", "6", "8"], "Even ends in",
                GREEN, w=5.60, h=0.72, size=26)),
            capture(sl, lambda: V.digit_strip(
                sl, 0.90, 3.10, ["1", "3", "5", "7", "9"], "Odd ends in", RED,
                w=5.60, h=0.72, size=26)),
            capture(sl, ones_digit),
            capture(sl, lambda: (
                [V.flow_box(sl, 7.60, 2.15, 3.20, 0.56,
                            "Look at the ones digit")]
                + V.flow_arrow(sl, 9.20, 2.71, 9.20, 3.00)
                + [V.flow_box(sl, 7.90, 3.00, 2.60, 1.10,
                              "Is it 0, 2, 4, 6 or 8?", kind="decision")]
                + V.flow_arrow(sl, 9.20, 4.10, 9.20, 4.40, "yes")
                + [V.flow_box(sl, 8.35, 4.40, 1.70, 0.56, "EVEN", kind="end")]
                + V.flow_arrow(sl, 10.50, 3.55, 11.30, 3.55, "no")
                + [V.flow_box(sl, 11.30, 3.27, 1.55, 0.56, "ODD",
                              kind="end")])),
            capture(sl, lambda: V.rule_banner(
                sl, 7.30, 5.42, 5.30,
                "The rule works for any size number.", size=19, h=0.66)),
        ]

    return built(
        prs, "Only the Ones Digit Decides", "teacher", draw,
        [
            "SAY:",
            "- Even numbers end in 0, 2, 4, 6 or 8. Read them with me.",
            "- Odd numbers end in 1, 3, 5, 7 or 9.",
            "- Now look at 4736. Which digit tells us? Only the ones digit.",
            "- The 6 is on the even list, so 4736 is even.",
            "- Here is the whole thing as a flow chart. Follow the arrows.",
            "",
            "DO:",
            "- Cover everything except the ones digit with your hand.",
            "- Walk through the flow chart with two more numbers of your own.",
            "",
            "CLICK 1 - the even digits.",
            "CLICK 2 - the odd digits.",
            "CLICK 3 - the ones digit of 4736.",
            "CLICK 4 - the flow chart.",
            "CLICK 5 - why it always works.",
            "",
            "TEACHER NOTES:",
            "This is a place-value fact: every place above the ones is made of",
            "tens, and tens always share evenly. Only the ones can be left over.",
        ],
        prompt="You do not need to share a big number. Just look at one digit.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "137"), ("B", "246"), ("C", "385"), ("D", "419")]

    def draw(sl):
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.20, 2.65, 1.10, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.26, 0.55, 0.42, letter, size=20, bold=True,
                    color=V.BLUE)
            textbox(sl, x, 2.20, 2.65, 1.10, value, size=32, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2.85 + 1.325, 2.75, 2.80, 1.25, color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.55, 5.55, "B - 246 is even.",
                                  size=22, h=0.62))),
            capture(sl, lambda: (
                [s for s in V.digit_strip(
                    sl, 6.70, 3.50, ["0", "2", "4", "6", "8"], "Even ends in",
                    GREEN, w=5.60, h=0.64, size=22)]
                + [textbox(sl, 6.70, 4.32, 5.60, 0.86,
                           ["Only the ones digit matters. 246 ends in 6.",
                            "137 ends in 7, 385 in 5, 419 in 9 - all odd."],
                           size=17, bold=True, color=CHALK, space_after=4)])),
        ]

    return hinge(
        prs, "Which of these numbers is even?",
        "You do not need to share them out. Show me A, B, C or D.",
        draw,
        "Looking at the first digit instead of the last",
        "Students who choose A or C are reading left to right and stopping at "
        "a digit that happens to be even. Every place above the ones is built "
        "from tens, and tens always share evenly - so only the ones digit can "
        "ever leave something over.",
        [
            "SAY:",
            "- Four numbers. Only one of them is even.",
            "- You do not need to share them out. Which digit should you look at?",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - why only the ones digit matters.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        for index, digits in enumerate(("137", "246", "385", "419")):
            x = 1.10 + index * 3.05
            parts = V.numeral(sl, x, 2.40, digits, headers=["H", "T", "O"],
                              size=32)
            V.ring(sl, parts["xs"][2] + parts["digit_w"] / 2.0, 2.72, 0.50,
                   0.76)
            textbox(sl, x - 0.40, 3.60, 2.80, 0.44,
                    "ends in %s" % digits[-1], size=17, bold=True,
                    color=GREEN if digits[-1] in "02468" else RED,
                    align=PP_ALIGN.CENTER)
        V.digit_strip(sl, 1.10, 4.30, ["0", "2", "4", "6", "8"], "Even ends in",
                      GREEN, w=5.20, h=0.62, size=22)
        V.digit_strip(sl, 6.90, 4.30, ["1", "3", "5", "7", "9"], "Odd ends in",
                      RED, w=5.20, h=0.62, size=22)
        textbox(sl, 0.95, 5.20, 11.60, 1.10,
                ["Cover every digit except the last one. That is the only digit "
                 "that decides.",
                 "Hundreds and tens always share evenly, so they can never leave "
                 "anything over.",
                 "Check the ones digit against the two strips."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Only the Last Digit Decides",
        "Cover the number with your hand and leave just the ones digit showing.",
        draw,
        [
            "SAY:",
            "- Put your hand over 137 so only the 7 shows. Is 7 on the even list?",
            "- No. So 137 is odd.",
            "- Do the same for the other three. Cover, then check the last digit.",
            "- Hundreds and tens always share evenly. Only the ones can be left.",
            "",
            "DO:",
            "- Physically cover numbers on the board with a piece of card.",
            "- Do six more numbers this way before moving on.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    rows = [("even + even", "8 + 6 = 14", "EVEN", GREEN),
            ("odd + even", "7 + 4 = 11", "ODD", RED),
            ("odd + odd", "5 + 9 = 14", "EVEN", GREEN)]

    def draw(sl):
        steps = []
        for index, (label, sum_text, result, colour) in enumerate(rows):
            y = 2.20 + index * 1.10

            def one(y=y, label=label, sum_text=sum_text, result=result,
                    colour=colour):
                made = [textbox(sl, 1.10, y, 3.10, 0.70, label, size=22,
                                bold=True, color=CHALK,
                                anchor=MSO_ANCHOR.MIDDLE)]
                made.append(textbox(sl, 4.40, y, 3.10, 0.70, sum_text, size=24,
                                    bold=True, color=BLACK,
                                    align=PP_ALIGN.CENTER,
                                    anchor=MSO_ANCHOR.MIDDLE))
                made += V.object_card(sl, 7.90, y + 0.02, 2.10, 0.66, result,
                                      fill=V.PALE_GREEN if colour == GREEN
                                      else V.PALE_RED, line=colour, size=20)
                dots = V.pair_dots(sl, 10.30, y + 0.04,
                                   int(sum_text.split("= ")[1]), dot=0.13,
                                   per_row=4)
                made += [s for group in dots["pairs"] for s in group]
                made += dots["leftover"]
                return made

            steps.append(capture(sl, one))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 1.60, 5.62, 10.10,
            "Two leftovers make a pair - that is why odd plus odd is even.",
            size=21, h=0.66)))
        return steps

    return built(
        prs, "We Do: Adding Odd and Even Numbers", "turntalk", draw,
        [
            "SAY:",
            "- Even plus even. Try 8 plus 6. Is the answer odd or even?",
            "- Odd plus even. Try 7 plus 4. Turn and talk first.",
            "- Now the surprising one. Odd plus odd. 5 plus 9.",
            "- Both had one left over. Those two leftovers make a pair.",
            "",
            "DO:",
            "- Turn and talk before each reveal.",
            "- Do odd plus odd with real counters - push the two leftovers",
            "  together so the class sees them pair up.",
            "",
            "CLICK 1 - even plus even.",
            "CLICK 2 - odd plus even.",
            "CLICK 3 - odd plus odd.",
            "CLICK 4 - why odd plus odd is even.",
            "",
            "TEACHER NOTES:",
            "Odd plus odd is the one they get wrong. The counters explanation is",
            "what makes it stick, not the rule.",
        ],
        prompt="Predict first: will the answer be odd or even?",
        extra_icons=("whiteboard",),
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "always odd"), ("B", "always even"),
               ("C", "sometimes odd, sometimes even"), ("D", "always zero")]

    def draw(sl):
        textbox(sl, 0.95, 2.05, 11.45, 0.50,
                "odd  +  odd  =  ?", size=30, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)
        for index, (letter, value) in enumerate(options):
            x = 0.80 + index * 2.85
            V.panel(sl, x, 2.68, 2.65, 1.00, fill=V.PALE_BLUE, line=V.BLUE,
                    line_w=1.25)
            textbox(sl, x + 0.12, 2.74, 0.55, 0.40, letter, size=19, bold=True,
                    color=V.BLUE)
            textbox(sl, x + 0.10, 2.68, 2.45, 1.00, value, size=16, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.80 + 2.85 + 1.325, 3.18, 2.80, 1.15, color=GREEN)]
                + V.answer_banner(sl, 0.80, 3.90, 5.55, "B - always even.",
                                  size=22, h=0.62))),
            capture(sl, lambda: (
                [s for group in V.pair_dots(sl, 6.80, 4.02, 5, dot=0.22,
                                            per_row=3)["pairs"] for s in group]
                + V.pair_dots(sl, 6.80, 4.02, 5, dot=0.22,
                              per_row=3)["leftover"]
                + [s for group in V.pair_dots(sl, 9.30, 4.02, 7, dot=0.22,
                                              per_row=3)["pairs"] for s in group]
                + V.pair_dots(sl, 9.30, 4.02, 7, dot=0.22,
                              per_row=3)["leftover"]
                + [textbox(sl, 6.80, 5.02, 5.90, 0.44,
                           "The two leftovers pair up with each other.",
                           size=18, bold=True, color=GREEN)])),
        ]

    return hinge(
        prs, "What is odd plus odd?",
        "Try a few on your whiteboard first, then choose.",
        draw,
        "Expecting odd plus odd to stay odd",
        "Students who choose A are reasoning that odd is catching - if both "
        "parts are odd, the answer must be too. Counters settle it: each odd "
        "number has exactly one counter left over, and those two leftovers "
        "pair up with each other, so nothing is left at all.",
        [
            "SAY:",
            "- Odd plus odd. Try three or four on your whiteboard first.",
            "- 3 plus 5. 7 plus 9. 11 plus 13. What do you notice?",
            "- Now choose A, B, C or D. Boards up on three.",
            "",
            "DO:",
            "- Give them a full minute to test it before they answer.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the two leftovers pairing up.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        for index, (n, label) in enumerate(((5, "5 is odd"), (7, "7 is odd"))):
            x = 1.20 + index * 3.60
            parts = V.pair_dots(sl, x, 2.40, n, dot=0.28, per_row=3)
            textbox(sl, x - 0.30, 3.70, 3.20, 0.44, label, size=19, bold=True,
                    color=RED, align=PP_ALIGN.CENTER)
            textbox(sl, x - 0.30, 4.10, 3.20, 0.44, "one left over", size=16,
                    bold=True, color=RED, align=PP_ALIGN.CENTER)
        V.pair_dots(sl, 8.90, 2.40, 2, dot=0.28, per_row=1)
        textbox(sl, 8.20, 3.70, 3.60, 0.84,
                "The two leftovers make a pair of their own.", size=19,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 4.90, 11.60, 1.20,
                ["Every odd number has exactly one counter left over.",
                 "Put two odd numbers together and those two leftovers find "
                 "each other.",
                 "Nothing is left at all, so the answer is even."],
                size=19, color=BLACK, space_after=5)

    return reteach(
        prs, "Why Odd Plus Odd is Even",
        "Two leftovers make a pair of their own.",
        draw,
        [
            "SAY:",
            "- Five counters. Two pairs and one left over.",
            "- Seven counters. Three pairs and one left over.",
            "- Now push the two leftovers together. What have they made?",
            "- A pair. So nothing is left over, and the answer is even.",
            "",
            "DO:",
            "- Do this with real counters on the floor or the visualiser.",
            "- Repeat with 3 and 9, then 11 and 5.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _worked_1(sl, px, py):
    parts = V.numeral(sl, px + 1.10, py + 0.10, "5382", headers=THTO, size=30)
    V.ring(sl, parts["xs"][3] + parts["digit_w"] / 2.0, py + 0.40, 0.50, 0.74)
    textbox(sl, px + 0.22, py + 1.32, 4.60, 0.86,
            ["Step 1: cover everything except the ones digit.",
             "Step 2: the ones digit is 2.",
             "Step 3: 2 is on the even list."],
            size=14, color=BLACK, space_after=5)
    textbox(sl, px + 0.22, py + 2.26, 4.60, 0.46, "5382 is EVEN", size=21,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, px + 0.22, py + 2.78, 4.60, 0.56,
            "Write the number, ring the ones digit, then write odd or even.",
            size=14, color=CHALK, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        made = []
        cell = w / 4.0
        for index, number in enumerate((6, 9, 12, 15)):
            bx = x + index * cell
            made.append(textbox(sl, bx, y, cell - 0.10, 0.32,
                                "(%s)  %d counters" % ("abcd"[index], number),
                                size=14, bold=True, color=CHALK))
            parts = V.pair_dots(sl, bx + 0.16, y + 0.38, number, dot=0.19,
                                per_row=3)
            made += [s for group in parts["pairs"] for s in group]
            made += parts["leftover"]
            made.append(textbox(sl, bx, y + 1.42, cell - 0.10, 0.32,
                                "odd / even?", size=14, bold=True, color=CHALK))
        return made

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) Odd or even? 47, 130, 296, 815, 1 004.",
                         "(f) Write down three even numbers between 60 and 70.",
                         "(g) Follow the flow chart for 8 253. Which ending do "
                         "you land on, and why?"],
                        size=17, color=BLACK, space_after=5)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Odd or Even?",
        ["Cover all but the ones digit", "Check the two lists", "Write odd or even"],
        "Worked example - set it out like this", _worked_1,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Share them into twos",
             "draw": mild},
            {"tier": "warm", "label": "Part 2", "blurb": "Now use the ones digit",
             "draw": warm},
        ],
        "Ring the ones digit on every number before you answer.",
        [
            "SAY:",
            "- Your turn, in your grid book.",
            "- Part 1: pair up the counters and see what is left over.",
            "- Part 2: you do not need counters. Use the ones digit.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides.",
            "- Counters on the tables for anyone still pairing.",
            "- Print the Enabling Scaffold for anyone who needs the counters",
            "  already drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) even, (b) odd, (c) even, (d) odd.",
            "Part 2 answers: (e) odd, even, even, odd, even. (f) any three of",
            "60, 62, 64, 66, 68. (g) odd - the ones digit is 3.",
            "",
            "WATCH FOR:",
            "- 1 004 in (e). A student who says odd has looked at the 1.",
        ],
    )


def _worked_2(sl, px, py):
    parts = V.pair_dots(sl, px + 0.60, py + 0.20, 5, dot=0.20, per_row=3)
    parts2 = V.pair_dots(sl, px + 2.60, py + 0.20, 7, dot=0.20, per_row=3)
    textbox(sl, px + 0.22, py + 1.05, 4.60, 1.45,
            ["Every odd number has exactly one left over.",
             "Put two odd numbers together and the two leftovers pair up.",
             "So odd plus odd is ALWAYS even, not just sometimes."],
            size=14, color=BLACK, space_after=4)
    textbox(sl, px + 0.22, py + 2.58, 4.60, 0.46,
            "A pattern is proved, not just noticed.", size=17, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(h) Will 24 + 36 be odd or even? Predict first, then "
                         "check.",
                         "(i) Test odd - even with three examples. Is the answer "
                         "always the same?",
                         "(j) Ali says 3 + 5 + 7 is even because odd plus odd is "
                         "even. Is Ali right? Explain."],
                        size=17, color=BLACK, space_after=5)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(k) Explain why the sum of three odd numbers is "
                         "always odd. Use counters in your explanation.",
                         "(l) Odd and even only work for whole numbers. Use 3.6 "
                         "to explain why the question does not work for "
                         "decimals.",
                         "(m) Order 0.25, 0.4 and 0.375. Which of them is made "
                         "of an odd number of hundredths?"],
                        size=16, color=BLACK, space_after=4)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Odd and Even Patterns",
        ["Predict", "Test it", "Explain why it always works"],
        "New move - proving a pattern", _worked_2,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Patterns in adding",
             "draw": warm},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: generalising, and the edge of the rule",
             "draw": spicy, "size": 16},
        ],
        "Predict before you calculate. Every answer needs a because.",
        [
            "SAY:",
            "- Move here when Parts 1 and 2 are done.",
            "- Predict first, every time. Then check.",
            "- The tip box shows what proving a pattern looks like.",
            "- The Extension asks you to explain, not just answer.",
            "",
            "DO:",
            "- Counters available for anyone building an explanation.",
            "- Print the Extension sheet for anyone who wants more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (h) even. (i) odd + even is always odd.",
            "(j) Ali is wrong - 3 + 5 is even, but adding the odd 7 makes it",
            "odd again. 15 is odd.",
            "Extension: (k) two of them pair up their leftovers, then the third",
            "leftover has no partner. (l) 3.6 is not a whole number of ones, so",
            "there is nothing to share into twos - the question only works for",
            "whole numbers. (m) 0.25 < 0.375 < 0.4; 0.25 is 25 hundredths, an",
            "odd number of hundredths.",
            "",
            "WATCH FOR:",
            "- (j) is the sorter. A student who says Ali is right has applied",
            "  the rule once and stopped.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Place Value: Odd and Even Numbers",
    header_notes=[
        "SAY:",
        "- We have looked at what each place is worth, and at big numbers.",
        "- Today we look at what one digit on its own can tell us.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 2, Session 3 of 5. Odd and even is a place-value fact:",
        "every place above the ones is built from tens, and tens always share",
        "evenly, so only the ones digit can leave anything over.",
        "You need counters, about 25 per pair.",
    ],
    review_focus="Reading a Thermometer to the Nearest Marking",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Reading a thermometer.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from the measurement work earlier in the year. The",
        "skill being recalled is working out what one small space is worth",
        "before reading the level.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Sharing Into Twos",
    launch_materials="Counters - about 25 per pair of students",
    launch_notes=[
        "SAY:",
        "- For the Launch you need counters and a partner.",
        "",
        "DO:",
        "- Count out about 25 counters per pair before the lesson.",
        "- Anything works: bottle tops, pegs, blocks.",
    ],
    launch=launch,
    intention="We are learning to say whether a number is odd or even and to "
              "explain why.",
    criteria=["I can share counters into twos and say if any are left over.",
              "I can say if a number is odd or even by looking at the ones "
              "digit.",
              "I can explain the pattern when odd and even numbers are added."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone - it is sharing counters.",
        "The second is the digit rule. The third is the reasoning, and it is",
        "what the second hinge question checks.",
    ],
    word_a="Even",
    word_b="Odd",
    mini_a=mini_even,
    mini_b=mini_odd,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_even,
    vocab_b=vocab_odd,
    explore_title="Odd and Even Numbers",
    explore_notes=[
        "SAY:",
        "- For the Explore you need counters, your whiteboard and your grid",
        "  book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the counters already drawn.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show how you know.",
    exit_questions=("Is 3 706 odd or even? How do you know?",
                    "Mia says odd plus odd is odd. Is Mia right? Explain."),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=19,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Two questions. Both need a reason.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "",
        "TEACHER NOTES:",
        "Answers: even - the ones digit is 6. Mia is not right; the two",
        "leftovers pair up, so odd plus odd is even.",
        "",
        "WATCH FOR:",
        "- Question 1 answered odd. That student looked at the 3, not the 6.",
    ],
    reflect_criteria=["I can share counters into twos and see what is left "
                      "over.",
                      "I can use the ones digit to say odd or even.",
                      "I can explain the pattern when odd and even are added."],
    reflect_question="Turn and talk: why does only the ones digit matter?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why only the ones digit matters.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: tens, hundreds and thousands always share evenly, so only",
        "the ones can leave something over.",
        "Tomorrow we take the place-value chart the other way - to the right.",
    ],
)
