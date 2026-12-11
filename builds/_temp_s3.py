"""
Session 3 - Temperature All Around Us (Year 3/4, Term 3 Week 10).

The review / open-ended / application session. No new main concept: the I Do,
We Do and both hinges revisit the moves from Sessions 1 and 2 - reading a
scale, valuing a space, and judging whether a reading is sensible - and put
them to work on real problems where students have to choose the strategy.

Core descriptors: VC2M3M02 and VC2M4M01, the second of which names digital
instruments as well as scaled ones, which is what the first I Do picks up.
Floor: VC2M2M01 - compare and order. Ceiling: VC2M5M01 - choose the
instrument, find the change, and justify the order.
"""

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, CHALK, GREEN, RED, ORANGE, BLUE, WHITE, add_shape, capture, textbox,
)
import _temp_vis as V
from _temp_common import (
    band_panel, built, hinge, reteach, review_slide, you_do_slide, vocab_card,
)


# ======================================================================================
# Daily Review - Subtraction with regrouping across place values
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Subtraction with Regrouping",
        "Ones first, then tens, then hundreds. When the top digit is too small, "
        "rename from the column on its left: 1 ten becomes 10 ones.",
        [
            {"q": "62 - 35", "a": "27   (rename 1 ten, so 12 - 5 = 7)"},
            {"q": "403 - 158", "a": "245   (rename twice, across the zero)"},
            {"q": "520 - 274", "a": "246   (rename a ten, then a hundred)"},
            {"q": "1000 - 365", "a": "635   (rename all the way from the "
                                     "thousand)"},
        ],
        [
            "SAY:",
            "- Daily Review first. Whiteboards out.",
            "- Read the reminder at the top with me.",
            "- Number 1. Is the top digit in the ones big enough?",
            "- Boards up when you have it.",
            "",
            "DO:",
            "- Give about 45 seconds per question, then reveal.",
            "- Take one student's renaming out loud before each reveal.",
            "",
            "CLICK 1 to 4 - the answers, one at a time.",
            "",
            "TEACHER NOTES:",
            "Say rename, not borrow. The value is not borrowed and given back -",
            "it is the same amount written in a different unit.",
            "Questions 2 and 4 rename across a zero, which is the hard case.",
            "",
            "WATCH FOR:",
            "- Students who take the smaller digit from the larger one whichever",
            "  way round it sits, and write 155 for question 2.",
        ],
        question_size=28,
        answer_size=18,
    )


# ======================================================================================
# Number Fluency - short division with renaming and remainders
# ======================================================================================

FLUENCY_MODEL = dict(
    title="I Do: 475 divided by 4",
    icon_name="teacher",
    divisor="4",
    digits=["4", "7", "5"],
    quotient=[],
    steps=[
        {"q": (0, "1"),
         "text": "4 hundreds shared by 4 is 1 hundred. Nothing left over."},
        {"q": (1, "1"), "rn": (2, "3"),
         "text": "7 tens shared by 4 is 1 ten, with 3 tens left over.",
         "flag": "RENAME: 3 tens become 30 ones."},
        {"q": (2, "8"), "rem": (3, "3"),
         "text": "30 ones and 5 ones is 35 ones. 35 shared by 4 is 8, with 3 "
                 "left over. That 3 is the remainder."},
    ],
    answer="475 divided by 4 = 118 r 3",
    check="Check: 118 x 4 = 472, and 472 + 3 = 475.",
    note_lines=[
        "SAY:",
        "- Same set-out again. Today one of them will not share out evenly.",
        "- Hundreds. Then the tens, with a rename.",
        "- 35 ones shared by 4 is 8 each, and 3 are left over.",
        "- Those 3 cannot be shared again, so we write them as a remainder.",
        "- We write r 3 after the answer.",
        "",
        "DO:",
        "- Write it in your own book on the visualiser as you click.",
        "- Show the check: multiply back, then add the remainder.",
        "",
        "CLICK 1 - the hundreds.",
        "CLICK 2 - the tens, and the rename.",
        "CLICK 3 - the ones, and the remainder.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "A remainder is what is left when there is not enough to give everyone",
        "one more. It is never bigger than the divisor - use that as a check.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 638 divided by 5",
    icon_name="whiteboard",
    divisor="5",
    digits=["6", "3", "8"],
    quotient=[],
    steps=[
        {"q": (0, "1"), "rn": (1, "1"),
         "text": "6 hundreds shared by 5 is 1 hundred, with 1 hundred left over.",
         "flag": "RENAME: 1 hundred becomes 10 tens."},
        {"q": (1, "2"), "rn": (2, "3"),
         "text": "10 tens and 3 tens is 13 tens. 13 tens shared by 5 is 2 tens, "
                 "with 3 tens left over.",
         "flag": "RENAME: 3 tens become 30 ones."},
        {"q": (2, "7"), "rem": (3, "3"),
         "text": "30 ones and 8 ones is 38 ones. 38 shared by 5 is 7, with 3 "
                 "left over."},
    ],
    answer="638 divided by 5 = 127 r 3",
    check="Check: 127 x 5 = 635, and 635 + 3 = 638.",
    note_lines=[
        "SAY:",
        "- Your turn. Set it out on your whiteboard exactly like mine.",
        "- Two renames and a remainder in this one.",
        "- Boards up when you have the whole answer, remainder and all.",
        "",
        "DO:",
        "- Scan every board before you click.",
        "- Reveal one step at a time so students can check their own set-out.",
        "",
        "CLICK 1 - the hundreds, and the first rename.",
        "CLICK 2 - the tens, and the second rename.",
        "CLICK 3 - the ones, and the remainder.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "The remainder 3 is smaller than the divisor 5, so it cannot be shared",
        "again. Ask a student to say why before you reveal click 4.",
        "",
        "WATCH FOR:",
        "- Students who write the remainder as part of the quotient, giving",
        "  1273 instead of 127 r 3.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Renaming and Remainders",
    worked=dict(
        divisor="4",
        digits=["5", "1", "7"],
        quotient=["1", "2", "9"],
        renames={1: "1", 2: "3"},
        remainder="1",
        answer="517 divided by 4 = 129 r 1",
        hints=["5 hundreds by 4 is 1 hundred, 1 left.",
               "RENAME: 1 hundred becomes 10 tens, so 11 tens.",
               "11 tens by 4 is 2 tens, 3 tens left. RENAME to 37 ones.",
               "37 by 4 is 9, with 1 left over."],
    ),
    hint_size=12,
    questions=[
        ("486 divided by 2", "243"),
        ("729 divided by 3", "243"),
        ("675 divided by 5", "135"),
        ("945 divided by 7", "135"),
        ("823 divided by 6", "137 r 1"),
        ("934 divided by 8", "116 r 6"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books now. Copy the worked example set-out on the left.",
        "- Each question is a little harder than the one before it.",
        "- The last two have remainders. Write them as r and the number.",
        "",
        "DO:",
        "- About 6 minutes. Circulate and check set-out, not just answers.",
        "- Reveal the answers one at a time at the end.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Every remainder here is smaller than its divisor. If a student writes",
        "one that is not, they have stopped sharing too early.",
        "",
        "WATCH FOR:",
        "- Students who round the remainder away and write 117 for question 5.",
    ],
)


# ======================================================================================
# Launch - the day it warmed up
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: V.weather_card(
                sl, 1.60, 2.35, 3.40, 1.75, "7 in the morning", "9 C",
                note="jumper weather", tint=V.PALE_BLUE, edge=V.COLD)),
            capture(sl, lambda: V.weather_card(
                sl, 5.60, 2.35, 3.40, 1.75, "3 in the afternoon", "24 C",
                note="t-shirt weather", tint=V.PALE_RED, edge=V.WARM)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.60, 4.40, 7.40,
                "How much warmer did it get?", size=24, h=0.72, colour=V.BLUE)),
            capture(sl, lambda: [
                textbox(sl, 1.60, 5.35, 10.90, 0.80,
                        "Today we use everything from this week: read it, "
                        "compare it, and work out the change.",
                        size=21, bold=True, color=GREEN)]),
        ]

    return built(
        prs, "The Day It Warmed Up", "turntalk", draw,
        [
            "SAY:",
            "- Here are two readings from the same day.",
            "- Nine degrees at seven in the morning. Cold.",
            "- Twenty-four by three in the afternoon.",
            "- Turn and tell your partner how much warmer it got.",
            "- Hold that number. We will check it in the I Do.",
            "",
            "DO:",
            "- Take three answers without saying which is right.",
            "- If your class has a real thermometer, read it now and write the",
            "  number on the board.",
            "",
            "CLICK 1 - the morning reading.",
            "CLICK 2 - the afternoon reading.",
            "CLICK 3 - the question.",
            "CLICK 4 - what today is about.",
            "",
            "TEACHER NOTES:",
            "No new concept today. Everything is a review of Sessions 1 and 2,",
            "applied to problems where students choose the strategy.",
        ],
        prompt="Two readings from one day. What do you notice?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_digital(sl, cx, top, cw, ch):
    return V.digital_readout(sl, cx - 1.25, top + 0.72, 2.50, 0.90, "22.4 C",
                             size=34, label="a digital thermometer",
                             label_size=14)


def mini_difference(sl, cx, top, cw, ch):
    made = V.difference_line(sl, cx - 1.85, top + 1.70, 3.70, 0, 20, 5, 15,
                             "difference = 10", major=5, size=14)
    return made["line"] + made["jump"]


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Digital. The instrument shows the number for you.",
    "- Difference. How far apart two temperatures are.",
    "",
    "DO:",
    "- Choral read each word twice.",
    "- Have students show the difference with two hands held apart.",
    "",
    "TEACHER NOTES:",
    "Difference is the word that unlocks every change question today. Say it",
    "as the gap between two readings, not as take away.",
]


def vocab_digital(prs):
    def example(sl, x, y, w, h):
        V.digital_readout(sl, x + 1.30, y + 0.35, 2.70, 1.05, "22.4 C", size=38,
                          label="it gives you the number", label_size=15)
        textbox(sl, x + 0.30, y + 2.00, 4.70, 0.70,
                "Nothing to count. Read it and write it down.", size=16,
                color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y, w, h):
        V.thermometer(sl, x + 1.55, y + 0.10, 1.70, 0, 50, 10, minor=5,
                      value=22, unit=None, label_size=13)
        textbox(sl, x + 0.30, y + 2.50, 4.70, 0.40,
                "this one is scaled - you have to read it", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Digital",
        "A digital instrument shows the measurement as a number on a screen. A "
        "scaled instrument makes you read it off marks.",
        ["The screen gives you 22.4 straight away.",
         "You still have to write the unit yourself."],
        ["This thermometer has no screen.",
         "You work out the spaces, then read the column."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A digital instrument shows the number on a screen.",
            "- Look at the reading. Twenty-two point four degrees Celsius.",
            "- No spaces to count. That is the difference.",
            "- Now the scaled one. What do you have to do here?",
            "",
            "DO:",
            "- Choral read the word, then the definition.",
            "- Ask which kind of thermometer is in the classroom.",
            "",
            "TEACHER NOTES:",
            "The content descriptor names both scaled and digital instruments.",
            "Digital is easier to read but you still have to know whether the",
            "number is sensible - that is Session 1's benchmark work.",
        ],
    )


def vocab_difference(prs):
    def example(sl, x, y, w, h):
        made = V.difference_line(sl, x + 0.55, y + 1.75, 4.20, 0, 30, 10, 25,
                                 "difference = 15 degrees", major=10, size=15)
        textbox(sl, x + 0.30, y + 2.20, 4.70, 0.44,
                "from 10 up to 25 is a gap of 15", size=16, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        return made

    def nonexample(sl, x, y, w, h):
        for index, (label, value, tint, edge) in enumerate(
                (("Morning", "10 C", V.PALE_BLUE, V.COLD),
                 ("Afternoon", "25 C", V.PALE_RED, V.WARM))):
            V.weather_card(sl, x + 0.45 + index * 2.45, y + 0.45, 2.10, 1.45,
                           label, value, tint=tint, edge=edge, place_size=15,
                           temp_size=26)
        textbox(sl, x + 0.30, y + 2.15, 4.70, 0.62,
                "35 degrees - that is the two added, not the gap between them",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Difference",
        "The difference between two temperatures is how far apart they are. We "
        "find it by subtracting the smaller from the larger.",
        ["The jump from 10 up to 25 is 15 degrees.",
         "25 take away 10 is 15."],
        ["Adding the two readings gives 35.",
         "That is not how far apart they are."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- The difference is how far apart two temperatures are.",
            "- Look at the jump on the line. Ten up to twenty-five.",
            "- That gap is fifteen degrees. Twenty-five take away ten.",
            "- Now the non-example. Why is thirty-five wrong?",
            "",
            "DO:",
            "- Choral read the word, then the definition.",
            "- Trace the jump on the line with a finger before you talk.",
            "",
            "TEACHER NOTES:",
            "Adding instead of subtracting is the single most common error in",
            "change questions. Show the jump on a line every time.",
        ],
    )


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        x, y, h = 2.10, 2.40, 2.45
        return [
            capture(sl, lambda: (
                [shape for group in V.thermometer(
                    sl, x, y, h, 0, 50, 10, minor=5, value=22, unit=None,
                    label_size=14).values() for shape in group]
                + [textbox(sl, 1.20, 5.62, 3.30, 0.40, "Scaled", size=20,
                           bold=True, color=CHALK, align=PP_ALIGN.CENTER)])),
            capture(sl, lambda: [
                textbox(sl, 5.30, 2.60, 3.10, 1.30,
                        ["Spaces of 2.", "Two spaces above 20.",
                         "So 22 degrees C."], size=19, color=BLACK,
                        space_after=6)]),
            capture(sl, lambda: (
                V.digital_readout(sl, 9.10, 2.70, 3.10, 1.05, "22.0 C", size=36,
                                  label="Digital", label_size=20))),
            capture(sl, lambda: [
                textbox(sl, 8.70, 4.20, 3.90, 1.30,
                        ["No spaces to count.", "The screen does the reading.",
                         "Same temperature."], size=19, color=BLACK,
                        space_after=6)]),
            capture(sl, lambda: V.answer_banner(
                sl, 1.20, 6.20, 11.40,
                "Both instruments show the same temperature. Only the reading "
                "job is different.", size=21, h=0.66)),
        ]

    return built(
        prs, "Two Instruments, One Temperature", "teacher", draw,
        [
            "SAY:",
            "- This is a scaled thermometer. We read it the way we did all week.",
            "- The spaces are worth 2. The column is two spaces above 20.",
            "- Twenty-two degrees Celsius.",
            "- Now a digital one, measuring the same air.",
            "- No spaces. The screen gives you the number.",
            "- Same temperature. Only the reading job changed.",
            "",
            "DO:",
            "- Point at the two-space gap as you count it.",
            "- Ask which they would rather use, and why, before the last click.",
            "",
            "CLICK 1 - the scaled thermometer.",
            "CLICK 2 - how we read it.",
            "CLICK 3 - the digital thermometer.",
            "CLICK 4 - how we read that one.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "The content descriptor names both kinds of instrument. Digital is",
            "quicker but it does not tell you whether the number is sensible -",
            "that is still the benchmarks from Session 1.",
        ],
        prompt="Same air, two instruments. Do they agree?",
    )


def i_do_2(prs):
    def draw(sl):
        lx, ly, lw = 1.30, 4.55, 10.70
        return [
            capture(sl, lambda: V.degree_line(sl, lx, ly, lw, 0, 30, major=5,
                                              marks=(9, 24))),
            capture(sl, lambda: [
                textbox(sl, 1.30, 2.30, 10.70, 0.50,
                        "Step 1. Mark the morning reading, 9, and the afternoon "
                        "reading, 24.", size=20, color=BLACK)]),
            capture(sl, lambda: V.degree_jump(
                sl, lx, ly, lw, 0, 30, 9, 24, "the change is 15 degrees",
                size=19)),
            capture(sl, lambda: [
                textbox(sl, 1.30, 2.90, 10.70, 0.50,
                        "Step 2. The difference is the jump between them, not "
                        "the two added together.", size=20, color=BLACK)]),
            capture(sl, lambda: [
                textbox(sl, 1.30, 5.50, 10.70, 0.50,
                        "Step 3. 24 take away 9 is 15.", size=20, color=BLACK)]),
            capture(sl, lambda: V.answer_banner(
                sl, 1.30, 6.10, 10.70, "It got 15 degrees C warmer.", size=25,
                h=0.72)),
        ]

    return built(
        prs, "How Much Did It Change?", "teacher", draw,
        [
            "SAY:",
            "- Here is a degree line. Nine in the morning, twenty-four later.",
            "- Step 1. I mark both readings on the line.",
            "- Step 2. The difference is the jump from one to the other.",
            "- Watch that arrow. That is what we are measuring.",
            "- Step 3. Twenty-four take away nine is fifteen.",
            "- It got fifteen degrees warmer.",
            "",
            "DO:",
            "- Trace the jump with your finger before you say the subtraction.",
            "- Go back to the Launch guesses and check them against this.",
            "",
            "CLICK 1 - the degree line with both readings marked.",
            "CLICK 2 - step 1.",
            "CLICK 3 - the jump between them.",
            "CLICK 4 - step 2.",
            "CLICK 5 - step 3, the subtraction.",
            "CLICK 6 - the answer.",
            "",
            "TEACHER NOTES:",
            "Draw the jump every time, even when students can do it in their",
            "heads. The picture is what stops them adding the two readings.",
        ],
        prompt="Draw the jump first. The subtraction comes second.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "4, 12, 19, 21.5"), ("B", "4, 12, 21.5, 19"),
               ("C", "21.5, 19, 12, 4"), ("D", "4, 19, 12, 21.5")]

    def draw(sl):
        for index, (letter, text) in enumerate(options):
            ox = 0.90 + index * 3.05
            V.panel(sl, ox, 2.30, 2.75, 1.15, fill=V.PALE_BLUE, line=BLUE,
                    line_w=1.25)
            textbox(sl, ox + 0.10, 2.36, 0.55, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            textbox(sl, ox + 0.10, 2.78, 2.55, 0.50, text, size=20, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.90 + 1.375, 2.87, 2.90, 1.30, color=GREEN)]
                + V.answer_banner(sl, 0.90, 3.60, 11.55,
                                  "A - coldest to hottest is 4, 12, 19, 21.5.",
                                  size=24, h=0.66))),
            capture(sl, lambda: V.temp_line(
                sl, 1.60, 5.05, 10.00,
                [(0.06, "4 C", V.COLD), (0.34, "12 C", V.COLD),
                 (0.66, "19 C", V.WARM), (0.90, "21.5 C", V.WARM)],
                left_label="colder", right_label="hotter", label_w=1.60)),
        ]

    return hinge(
        prs, "Which row puts these in order, coldest first?",
        "The four readings are 12 C, 4 C, 21.5 C and 19 C. Write A, B, C or D.",
        draw,
        "Reading 21.5 as smaller than 19",
        "Students who choose B compared the 5 in 21.5 with the 9 in 19 and put "
        "21.5 first. Point at the whole numbers: 21 is already bigger than 19 "
        "before the half is counted.",
        [
            "SAY:",
            "- Four temperatures. One row has them coldest to hottest.",
            "- Careful with the one that has a decimal in it.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "- Ask a student who chose A where 21.5 sits and why.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the four readings placed on a colder-to-hotter line.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        V.temp_line(sl, 1.50, 3.30, 10.20,
                    [(0.06, "4 C", V.COLD), (0.34, "12 C", V.COLD),
                     (0.66, "19 C", V.WARM), (0.90, "21.5 C", V.WARM)],
                    left_label="colder", right_label="hotter", label_w=1.60)
        textbox(sl, 1.50, 4.20, 10.20, 0.90,
                "Put each reading on the line first. The order is then just "
                "left to right.", size=22, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)
        for index, (text, colour) in enumerate(
                (("21.5 is 21 and a half.", BLACK),
                 ("21 is already more than 19.", BLACK),
                 ("So 21.5 goes last, not first.", GREEN))):
            textbox(sl, 3.20, 5.20 + index * 0.52, 7.00, 0.48, text, size=21,
                    bold=(index == 2), color=colour)

    return reteach(
        prs, "Put Them On a Line First",
        "When you are not sure of the order, place them on a line and read it "
        "left to right.",
        draw,
        [
            "SAY:",
            "- Four readings. Place each one on the line before you order them.",
            "- Four goes near the cold end. Twelve next.",
            "- Nineteen. And twenty-one and a half.",
            "- Now read the line from left to right. That is your order.",
            "- Twenty-one and a half is twenty-one AND a bit more.",
            "",
            "DO:",
            "- Point at each mark as you place it.",
            "- Then hide the line and ask them to order four new readings.",
            "",
            "TEACHER NOTES:",
            "Pitched at the Level 2 floor: order by position, no calculation.",
            "The decimal is the trap. Read the whole number first, every time.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    problems = [
        ("At 6 am it was 8 C. By noon it was 21 C. How much warmer did it get?",
         "13 degrees C warmer", "21 - 8 = 13"),
        ("An oven is at 180 C. It cools by 45 C. What temperature is it now?",
         "135 degrees C", "180 - 45 = 135"),
        ("The temperature rose 6 C and reached 23 C. What was it before?",
         "17 degrees C", "23 - 6 = 17"),
    ]

    def draw(sl):
        steps = []
        for index, (question, answer, working) in enumerate(problems):
            cx = 0.70 + index * 4.10
            V.panel(sl, cx, 2.15, 3.75, 2.35, fill=V.PALE_BLUE, line=BLUE,
                    line_w=1.5)
            textbox(sl, cx + 0.14, 2.24, 3.47, 0.44,
                    "Problem %d" % (index + 1), size=18, bold=True, color=BLUE)
            textbox(sl, cx + 0.14, 2.72, 3.47, 1.65, question, size=17,
                    color=BLACK)
            steps.append(capture(
                sl, lambda cx=cx, answer=answer, working=working: (
                    [textbox(sl, cx + 0.14, 4.66, 3.47, 0.42, working, size=20,
                             bold=True, color=CHALK, align=PP_ALIGN.CENTER)]
                    + V.answer_banner(sl, cx + 0.05, 5.16, 3.65, answer,
                                      size=19, h=0.62))))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.70, 6.10, 12.10,
            "Problem 3 is the tricky one - the change is given and the start is "
            "missing.", size=19, h=0.66, colour=V.BLUE)))
        return steps

    return built(
        prs, "We Do: Choose the Move", "whiteboard", draw,
        [
            "SAY:",
            "- Three problems. They do not all use the same move.",
            "- Read problem 1. What are we being asked for?",
            "- The difference. So we subtract the smaller from the larger.",
            "- Problem 2 is a cooling one. Problem 3 is different again.",
            "- Draw a jump on a line if it helps you see it.",
            "",
            "DO:",
            "- Do problem 1 with the class. Then 2 and 3 in pairs.",
            "- Boards up before each reveal.",
            "",
            "CLICK 1 - problem 1.",
            "CLICK 2 - problem 2.",
            "CLICK 3 - problem 3.",
            "CLICK 4 - why problem 3 is the different one.",
            "",
            "TEACHER NOTES:",
            "Problem 3 gives the change and the finish, and asks for the start.",
            "Students who add and get 29 have not drawn the jump. Send them",
            "back to the line.",
            "",
            "WATCH FOR:",
            "- Students who add the two numbers in problem 1 and answer 29.",
        ],
        prompt="Read it, decide the move, then work it out. Draw the jump if it "
               "helps.",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "0 to 10 C"), ("B", "0 to 50 C"), ("C", "35 to 42 C"),
               ("D", "0 to 250 C")]

    def draw(sl):
        for index, (letter, text) in enumerate(options):
            ox = 0.90 + index * 3.05
            V.panel(sl, ox, 2.30, 2.75, 1.15, fill=V.PALE_BLUE, line=BLUE,
                    line_w=1.25)
            textbox(sl, ox + 0.10, 2.36, 0.55, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            textbox(sl, ox + 0.10, 2.78, 2.55, 0.50, text, size=22, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)

        return [
            capture(sl, lambda: (
                [V.ring(sl, 0.90 + 3 * 3.05 + 1.375, 2.87, 2.90, 1.30,
                        color=GREEN)]
                + V.answer_banner(sl, 0.90, 3.60, 11.55,
                                  "D - a hot drink is about 80 degrees C.",
                                  size=24, h=0.66))),
            capture(sl, lambda: V.benchmark_strip(
                sl, 0.90, 4.40, 11.55, 1.05,
                [("20 C", "the room"), ("37 C", "your body"),
                 ("40 C", "a warm bath"), ("80 C", "a hot drink"),
                 ("100 C", "boiling water")], size=13, value_size=22)),
        ]

    return hinge(
        prs, "Which thermometer would you choose for a hot cup of tea?",
        "Think about where the reading will land. Write A, B, C or D.",
        draw,
        "Assuming 50 degrees must be hot enough",
        "Students who choose B know 50 is a big number for weather, so they "
        "assume it covers a hot drink. Tea is nearer 80 - past the top of that "
        "scale, so the thermometer could not show it at all.",
        [
            "SAY:",
            "- You need to measure a hot cup of tea.",
            "- Four thermometers. Which range would actually show the reading?",
            "- Think about roughly how hot tea is first.",
            "- Write the letter on your board. Boards up on three.",
            "",
            "DO:",
            "- Scan every board before you click.",
            "- Ask a student who chose D roughly how hot they think tea is.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the benchmarks that place a hot drink.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        V.benchmark_strip(sl, 0.75, 2.25, 11.80, 1.70,
                          [("0 C", "water freezes"), ("20 C", "a room"),
                           ("37 C", "your body"), ("80 C", "a hot drink"),
                           ("100 C", "water boils")],
                          size=15, value_size=30)
        textbox(sl, 0.75, 4.25, 11.80, 0.62,
                "Estimate first. Then pick a thermometer whose range holds "
                "your estimate.", size=21, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER)
        for index, (job, estimate, choice) in enumerate(
                (("A sick child", "about 38 C", "35 to 42 C"),
                 ("The classroom", "about 21 C", "0 to 50 C"),
                 ("A hot drink", "about 80 C", "0 to 250 C"))):
            cy = 5.05 + index * 0.58
            textbox(sl, 1.40, cy, 3.30, 0.46, job, size=19, bold=True,
                    color=BLACK)
            textbox(sl, 4.90, cy, 3.10, 0.46, estimate, size=19, color=CHALK)
            textbox(sl, 8.20, cy, 3.90, 0.46, choice, size=19, bold=True,
                    color=GREEN)

    return reteach(
        prs, "Estimate First, Then Choose",
        "You cannot choose a thermometer until you have guessed roughly how hot "
        "the thing is.",
        draw,
        [
            "SAY:",
            "- Look at the five benchmarks again. Read them with me.",
            "- A sick child. Roughly how hot? About thirty-eight.",
            "- So which range holds thirty-eight? Thirty-five to forty-two.",
            "- The classroom. About twenty-one. Zero to fifty holds that.",
            "- A hot drink. About eighty. Only the big one goes that high.",
            "",
            "DO:",
            "- Do the first row together, then the other two in pairs.",
            "- Ask for the estimate before the choice, every time.",
            "",
            "TEACHER NOTES:",
            "Pitched at the Level 2 floor: compare against a known benchmark.",
            "The order matters - estimate, then choose. Students who choose",
            "first are guessing.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _you_do_worked(sl, px, py):
    V.difference_line(sl, px + 0.40, py + 1.42, 4.20, 0, 30, 8, 21,
                      "difference = 13", major=10, size=14)
    V.steps_strip(sl, px + 0.30, py + 1.92, 4.40,
                  ["At 6 am 8 C, at noon 21 C.",
                   "Mark both, then draw the jump.",
                   "21 - 8 = 13."], size=13, h=0.36, gap=0.05)
    textbox(sl, px + 0.22, py + 3.18, 4.60, 0.42, "Answer: 13 degrees C warmer",
            size=20, bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def you_do_1(prs):
    def mild(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(a) Which is hotter, 14 C or 41 C?",
                         "(b) Order these coldest first: 9 C, 30 C, 17 C.",
                         "(c) From 10 C up to 15 C. What is the difference?",
                         "(d) From 20 C up to 26 C. What is the difference?"],
                        size=16, color=BLACK, space_after=8)]

    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(e) At 7 am it was 6 C. At 2 pm it was 19 C. How much "
                         "warmer did it get?",
                         "(f) A pie comes out of the oven at 190 C and cools by "
                         "65 C. What is it now?",
                         "(g) Order these coldest first: 22 C, 4 C, 22.5 C, "
                         "13 C."],
                        size=15, color=BLACK, space_after=6)]

    return you_do_slide(
        prs, "Your Turn (1 of 2): Compare and Change",
        ["Mark both readings", "Draw the jump", "Subtract"],
        "Worked example - set it out like this", _you_do_worked,
        [
            {"tier": "mild", "label": "Part 1", "blurb": "Compare and find gaps",
             "draw": mild, "h": 2.42},
            {"tier": "warm", "label": "Part 2", "blurb": "Change problems",
             "draw": warm, "h": 2.42},
        ],
        "Draw the jump on a line for every change question.",
        [
            "SAY:",
            "- Your turn now, in your grid book.",
            "- Look at the worked example on the left. Copy that set-out.",
            "- Part 1 is comparing. Part 2 asks you to find the change.",
            "- Everyone starts at Part 1.",
            "",
            "DO:",
            "- 10 minutes across both Your Turn slides.",
            "- Print the Enabling Scaffold for anyone who needs the lines drawn.",
            "",
            "TEACHER NOTES:",
            "Part 1 answers: (a) 41 degrees C, (b) 9, 17, 30, (c) 5 degrees,",
            "(d) 6 degrees.",
            "Part 2 answers: (e) 13 degrees C warmer, (f) 125 degrees C,",
            "(g) 4, 13, 22, 22.5.",
            "",
            "WATCH FOR:",
            "- Students who add in (e) and answer 25. Send them back to the",
            "  jump on the worked example.",
        ],
    )


def _you_do_2_worked(sl, px, py):
    V.difference_line(sl, px + 0.40, py + 1.42, 4.20, 0, 30, 11, 23,
                      "it rose 12 degrees", major=10, size=14)
    V.steps_strip(sl, px + 0.30, py + 1.92, 4.40,
                  ["It rose 12 C and finished at 23 C.",
                   "The jump ends at 23, so the start is 12 below.",
                   "23 - 12 = 11."], size=13, h=0.36, gap=0.05)
    textbox(sl, px + 0.22, py + 3.18, 4.60, 0.42,
            "Answer: it started at 11 degrees C", size=19, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    def warm(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(h) It rose 9 C and reached 25 C. What was it before?",
                         "(i) A freezer is 22 C colder than a 4 C fridge. Is it "
                         "above or below 0 C?",
                         "(j) Which thermometer for a warm bath: 0 to 10, 0 to "
                         "50, or 0 to 250?"],
                        size=15, color=BLACK, space_after=6)]

    def spicy(sl, x, y, w, h):
        return [textbox(sl, x, y, w, h,
                        ["(k) Monday 18 C, Tuesday 6 C warmer, Wednesday 4 C "
                         "colder than Tuesday. Order the three days.",
                         "(l) A thermometer runs 0 to 60 with a mark every 3. "
                         "Give two readings it can show and two it cannot.",
                         "(m) Sam says a 0 to 250 thermometer is best because "
                         "it measures the most. Is he right? Justify."],
                        size=15, color=BLACK, space_after=6)]

    return you_do_slide(
        prs, "Your Turn (2 of 2): Working Backwards",
        ["Read the tip box", "Draw the jump", "Explain your choice"],
        "New move - find the missing start", _you_do_2_worked,
        [
            {"tier": "warm", "label": "Part 3", "blurb": "Backwards and choosing",
             "draw": warm, "h": 2.20},
            {"tier": "spicy", "label": "Extension",
             "blurb": "Level 5: multi-step and justify", "draw": spicy,
             "h": 2.62},
        ],
        "Every Extension answer needs a reason, not just a number.",
        [
            "SAY:",
            "- Move to this slide when you have finished Parts 1 and 2.",
            "- The tip box on the left shows a new kind of question.",
            "- The change is given and the finish is given. The start is missing.",
            "- The Extension asks you to justify, not just answer.",
            "",
            "DO:",
            "- Point out the tip box before anyone starts the Extension.",
            "- Print the Extension sheet for students who want more of these.",
            "",
            "TEACHER NOTES:",
            "Part 3 answers: (h) 16 degrees C. (i) below 0 C, by 18 degrees.",
            "(j) 0 to 50, because a warm bath is about 40 degrees C.",
            "Extension answers: (k) Wednesday 20, Monday 18, Tuesday 24, so the",
            "order coldest first is Monday 18, Wednesday 20, Tuesday 24.",
            "(l) it can show 21 and 33; it cannot show 20 or 25.",
            "(m) no - the marks would be too far apart to read a small change,",
            "and most of the scale would never be used.",
            "",
            "WATCH FOR:",
            "- Students who add in (h) and answer 34. The finish is 25, so the",
            "  start has to be below it.",
        ],
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Temperature: All Around Us",
    header_notes=[
        "SAY:",
        "- Last session this week. No new idea today.",
        "- We take everything from Sessions 1 and 2 and use it on real problems.",
        "",
        "TEACHER NOTES:",
        "Term 3 Week 10, Session 3 of 3. Review, open-ended and application.",
        "The I Do, We Do and both hinges revisit the moves students wobbled on:",
        "valuing a space, judging a sensible reading, and finding a change.",
        "If a group is still stuck on Session 2's move, run its re-teach slide",
        "before the We Do here.",
    ],
    review_focus="Subtraction: Regrouping Across Place Values",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Subtraction with regrouping.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk and low stakes - this is recall",
        "practice, not new teaching.",
        "It also sets up today's lesson: every change question is a subtraction.",
    ],
    reviews=[daily_review],
    fluency_focus="Short Division with Renaming",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: The Day It Warmed Up",
    launch_materials="A thermometer, and this week's five benchmark temperatures",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your partner and your thinking.",
        "",
        "DO:",
        "- Have this week's five benchmark temperatures still visible.",
        "- Read the real classroom thermometer if you have one, and write the",
        "  number on the board for later.",
    ],
    launch=launch,
    intention="We are learning to use what we know about temperature to "
              "compare, order and solve problems.",
    criteria=["I can read a temperature from a thermometer.",
              "I can compare and order temperatures.",
              "I can work out the change between two temperatures and explain "
              "my answer."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Session 1 revisited, so it is reachable for",
        "everyone. The third is today's stretch and it is what hinge 1 checks.",
    ],
    word_a="Digital",
    word_b="Difference",
    mini_a=mini_digital,
    mini_b=mini_difference,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_digital,
    vocab_b=vocab_difference,
    explore_title="Temperature All Around Us",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, then your grid book.",
        "",
        "DO:",
        "- Print the Practice sheet only if your class needs paper today -",
        "  the Your Turn slides work straight into the grid book. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold before the lesson for the students who",
        "  need the degree lines already drawn.",
        "- Everyone else works straight off the Your Turn slides.",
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
    exit_questions=("At 7 am it was 6 C. At 2 pm it was 19 C. How much warmer "
                    "did it get?",
                    "Which thermometer would you use for a hot oven, and why?"),
    exit_blanks=["Answer: ____", "How I know: ____"],
    exit_size=18,
    exit_notes=[
        "SAY:",
        "- Last task of the week, on your whiteboard.",
        "- Two questions. Each one needs a reason as well as an answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them",
        "  up.",
        "",
        "TEACHER NOTES:",
        "Answers: 13 degrees C warmer, because 19 take away 6 is 13. A 0 to 250",
        "thermometer, because an oven is far hotter than boiling water.",
        "",
        "WATCH FOR:",
        "- Students who add in question 1 and answer 25. They have not drawn",
        "  the jump.",
        "- Use these two questions to decide who needs the Session 2 re-teach",
        "  revisited next week.",
    ],
    reflect_criteria=["I can read a temperature from a thermometer.",
                      "I can compare and order temperatures.",
                      "I can work out the change between two temperatures."],
    reflect_question="Turn and talk: where outside of maths would you use a "
                     "thermometer this week?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner where you would use a thermometer.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: cooking, checking a temperature when sick, the weather,",
        "a fish tank, a fridge.",
        "That closes the unit. Keep the five benchmark temperatures on display",
        "for the rest of the term.",
    ],
)
