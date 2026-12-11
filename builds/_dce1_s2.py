"""
DCE MODEL EXAMPLE - Grade 1 (Discovery 1) Session 2: Subtraction, counting back.

Core: VC2M1N04 (subtract within 20), extended past 20 as the planner does.
Floor: VC2MFN05 (take away from small collections). Ceiling: VC2M2N04.

Critical feature: start at the first number, say the number BEFORE as the
first count, and keep counting back past 10. The answer is where you land.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _dce1 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

DOTS = G.dots_row

# ======================================================================================
# Daily Review - half past
# ======================================================================================


def _clock(hour, minute=30):
    def draw(sl, x, y, w, h):
        G.clock(sl, x + w - 1.30, y - 0.05, 1.20, 1.20, hour, minute)
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Half Past",
        "Long hand on 6 means half past. Clock 3 shows half past 5; clock 4 shows "
        "half past 9.",
        [
            {"q": "What time is it?", "a": "half past 2", "draw": _clock(2)},
            {"q": "What time is it?", "a": "half past 10", "draw": _clock(10)},
            {"q": "1 hour later?", "a": "half past 6", "draw": _clock(5)},
            {"q": "1 hour earlier?", "a": "half past 8", "draw": _clock(9)},
        ],
        "Half past times. Long hand first, then the short hand.",
        ["Half past 3 for half past 2: the hour is the number the short hand has",
         "just PASSED. Finger on the short hand, which number did it pass?",
         "6 o'clock for half past 6: the long hand is back on 6, so still half past."])


def do_now(prs):
    return G.do_now(
        prs, "Count On",
        [
            {"q": "8 + 16 = ?", "a": "24"},
            {"q": "Jo did 9 + 4. She counted 9, 10, 11, 12. Fix it.",
             "a": "10, 11, 12, 13. 9 + 4 = 13"},
        ],
        [
            "SAY:",
            "- Do Now, from earlier this week. Write it... Chin it... Show me.",
            "",
            "CLICK 1 - start at 16: 17 to 24. 24.",
            "CLICK 2 - Jo counted the 9 again. First count is 10: 13.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 1's exit ticket error with new numbers. Sit with the",
            "students who got Session 1 Question 2 wrong first in the We Do.",
        ])


# ======================================================================================
# Number Fluency - subtraction (Y1-T4W9-S2): back to ten, tens and ones
# ======================================================================================

FLUENCY_FOCUS = "Subtraction"

FLUENCY_MODEL = dict(
    title="I Do: 14 - 6",
    base=G.margins("Subtraction"),
    steps=[
        ("Draw", "Draw 14: a row of 10 dots and 4 dots under it.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 10) + DOTS(3, 1, 4)),
        ("Back to ten", "Take away 4 first: cross out the 4. Back to 10.",
         [("x", 3, c) for c in range(1, 5)]),
        ("Take the rest", "6 is 4 and 2. Cross out 2 more from the ten.",
         [("x", 2, 10), ("x", 2, 9),
          ("t", 4, 1, "10 - 2 = 8", {"span": 6, "align": "l", "size": 15,
                                    "color": RED})]),
        ("Write", "Write it: 14 - 6 = 8. Box the answer.",
         cells(6, 1, "14-6=8") + [("box", 6, 6, 6)]),
    ],
    notes=[
        "SAY:",
        "- Watch me take 6 from 14. I draw it, cross out, then I write it.",
        "- First I take away 4 to get back to ten. 6 is 4 and 2, so 2 more to go.",
        "- 10 take away 2 is 8.",
        "",
        "DO:",
        "- Cross out one dot at a time as you count back.",
        "",
        "CLICK 1 - draw 14.",
        "CLICK 2 - cross out 4: back to 10.",
        "CLICK 3 - cross out 2 more: 8.",
        "CLICK 4 - write 14 - 6 = 8 and box it.",
        "",
        "TEACHER NOTES:",
        "Back to ten is the strategy the scope and sequence row chooses.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 13 - 8",
    base=G.margins("Subtraction"),
    steps=[
        ("Draw", "Draw 13: 10 dots, then 3 dots.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 10) + DOTS(3, 1, 3)),
        ("Back to ten", "Cross out the 3. Back to 10.", [("x", 3, c) for c in (1, 2, 3)]),
        ("Take the rest", "8 is 3 and 5. Cross out 5 more: 5 left.",
         [("x", 2, c) for c in range(6, 11)]),
        ("Write", "13 - 8 = 5.", cells(6, 1, "13-8=5") + [("box", 6, 6, 6)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. 13 take away 8. Draw it on your whiteboard like mine.",
        "- Back to ten first, then the rest.",
        "- Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 60 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - 13 drawn.",
        "CLICK 2 - 3 crossed out: back to 10.",
        "CLICK 3 - 5 more crossed out.",
        "CLICK 4 - 13 - 8 = 5.",
        "",
        "WATCH FOR:",
        "- 6: lost count of how many were crossed out. Count the crosses: 8.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Take Away",
    worked_steps=[
        ("", "", DOTS(0, 1, 10) + DOTS(1, 1, 2)),
        ("", "", [("x", 1, 1), ("x", 1, 2), ("x", 0, 10), ("x", 0, 9), ("x", 0, 8)]),
        ("", "", cells(3, 1, "12-5=7") + [("box", 3, 6, 6)]),
    ],
    caption="12 - 5 = 7",
    hints=["Take 2 to get back to 10.", "Then 3 more: 7.",
           "Green Q1-2, yellow Q3-4, red Q5-6."],
    questions=[("9 - 5", "4"), ("10 - 2", "8"), ("16 - 9", "7"),
               ("85 - 4", "81"), ("52 - 27", "25"), ("20 - 9 - 1", "10")],
    note_lines=[
        "SAY:",
        "- On whiteboards, one at a time. Six questions. Pick your colour: green 1 and 2, yellow",
        "  3 and 4, red 5 and 6.",
        "",
        "DO:",
        "- 4 minutes. Reveal the answers one at a time. Tick or fix.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Mild 9 - 5, 10 - 2; Core 16 - 9, 85 - 4; Spicy 52 - 27 (row Y1-T4W9-S2)",
        "and 20 - 9 - 1. 52 - 27 needs a ten renamed: accept a drawing.",
    ],
)


# ======================================================================================
# Launch - apples on the tree
# ======================================================================================

def launch(prs):
    def draw(sl):
        G.story_card(sl, "14 apples are on the tree. 5 fall off. How many apples are "
                         "left?")
        apples = G.array(sl, 1.40, 2.75, 2, 7, dot=0.55, gap=0.18, colour=RED)
        flat = [s for row in apples for s in row]
        return [
            capture(sl, lambda: G.strike(sl, flat[-5:])
                    + [textbox(sl, 7.20, 3.00, 5.40, 1.00,
                               "Taking away: some go.", size=22, bold=True,
                               color=CHALK)]),
            capture(sl, lambda: V.answer_banner(sl, 1.40, 4.90, 9.80,
                                                "14 - 5 = 9 apples", size=28, h=0.70)),
        ]

    return G.built(
        prs, "Apples on the Tree", "whiteboard", draw,
        G.answer_line("9 apples") + [
            "SAY:",
            "- Fourteen apples are on the tree. Then five fall off.",
            "- How many apples are left on the tree? 10 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- SCAN boards. 80%+ -> cold call: how did you work it out?",
            "  Less -> cover five dots one at a time, count what is left, re-ask.",
            "",
            "CLICK 1 - 5 fall off: taking away.",
            "CLICK 2 - 14 - 5 = 9.",
            "",
            "TRAP: writing 5, the apples that fell. Fix: ask what is left on the tree,",
            "child counts what stays.",
            "",
            "TEACHER NOTES:",
            "Take-away story that crosses back over ten. SC1.",
        ],
        prompt="Is it joining, taking away, equal groups or sharing?")


# ======================================================================================
# Vocabulary - count back, take away
# ======================================================================================

def mini_count_back(sl, cx, top, cw, ch):
    G.op_chip(sl, cx - 1.55, top + 0.55, "15", 0.75, fill=G.GREEN_BAND)
    textbox(sl, cx - 0.70, top + 0.60, 2.70, 0.70, "14, 13, 12", size=28, bold=True,
            color=ORANGE)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "start at 15, count backwards",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_take_away(sl, cx, top, cw, ch):
    dots = G.array(sl, cx - 1.30, top + 0.55, 1, 6, dot=0.34, gap=0.12, colour=BLUE)
    G.strike(sl, dots[0][-2:])
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "some go, find what is left",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two new words today. Read them with me.",
    "- Count back: start at a number and count backwards.",
    "- Take away: some go, and we find how many are left.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Both from VC2M1N04 (subtract using a variety of calculation strategies).",
]


def vocab_count_back(prs):
    def example(sl, x, y, w, h):
        G.hops_picture(sl, x + 0.30, y + 1.50, 4.70, 10, 16, 15, 3, back=True)

    def nonexample(sl, x, y, w, h):
        G.track_jumps(sl, x + 0.30, y + 1.50, 4.70, 10, 16, 15, 0)
        textbox(sl, x + 0.20, y + 0.25, 4.90, 0.60, "15, 14, 13 - says 15 again",
                size=22, bold=True, color=RED)

    return G.vocab(
        prs, "Count back",
        "Count back: start at a number and count backwards.",
        ["15 - 3: start at 15.", "Say 14, 13, 12. Answer 12."],
        ["15, 14, 13 counts 15 twice.", "That gives 13 - one too many."],
        example, nonexample,
        ["Count back: start at a number and count backwards.",
         "Example: 15 take away 3. 15 is in my head. 14, 13, 12.",
         "Non-example: 15, 14, 13. That counts the 15 again."],
        "Ask: count back from 22 with me, four less. Everyone, together, on three. "
        "Expect: 21, 20, 19, 18.")


def vocab_take_away(prs):
    def example(sl, x, y, w, h):
        dots = G.array(sl, x + 0.60, y + 0.80, 2, 7, dot=0.45, gap=0.14, colour=RED)
        G.strike(sl, [s for row in dots for s in row][-5:])

    def nonexample(sl, x, y, w, h):
        G.array(sl, x + 0.60, y + 0.50, 2, 7, dot=0.45, gap=0.14, colour=RED)
        G.array(sl, x + 0.60, y + 1.75, 1, 5, dot=0.45, gap=0.14, colour=ORANGE)

    return G.vocab(
        prs, "Take away",
        "Take away: some go, and we find how many are left.",
        ["14 apples, 5 fall off.", "14 - 5 = 9 are left."],
        ["14 apples and 5 MORE.", "14 + 5 = 19 joins - not take away."],
        example, nonexample,
        ["Take away: some go, and we find how many are left.",
         "Example: 14 apples, 5 fall off. 9 are left.",
         "Non-example: 14 and 5 more is joining, so we would add."],
        "Ask: 12 birds, 4 fly away. Joining or taking away? Fingers: 1 joining, 2 "
        "taking away. Voices off. Expect: 2.")


# ======================================================================================
# I Do - 15 - 7, then 24 - 6
# ======================================================================================

def i_do_1(prs):
    return G.count_slide(
        prs, "I Do: 15 - 7", "teacher", 15, 7, True, 5, 16,
        ["Start at the first number: 15. It is in my head. Ring it.",
         "Count back 7, a finger for each jump: 14, 13, 12, 11.",
         "Keep going past 10: 10, 9, 8. That is 7 jumps."],
        "15 - 7 = 8",
        G.answer_line("8") + [
            "SAY:",
            "- Fifteen is in my head. I count back seven.",
            "- Fourteen, thirteen, twelve, eleven. I keep going past ten.",
            "- Ten, nine, eight. Seven fingers, seven counts. I land on 8.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Where do I start? The first number.",
            "- What is the number BEFORE? That is my first count.",
            "- Where did I land? That is the answer.",
            "",
            "CHECK (mid-model): before click 3 - boards: I am at 11. How many more",
            "jumps back? Write it... Chin it... Show me. Expect: 3.",
            "",
            "CLICK 1 - 15 ringed: start here.",
            "CLICK 2 - 14, 13, 12, 11.",
            "CLICK 3 - 10, 9, 8.",
            "CLICK 4 - 15 - 7 = 8.",
            "",
            "TRAP: saying 15 as the first count. Fix: finger stays on 15, first",
            "count is 14, child redoes.",
            "EXTENSION: What is 15 - 8? How can 15 - 7 help?",
            "HELP: 15 counters in a line, child takes 7 away one at a time.",
            "",
            "TEACHER NOTES:",
            "Critical feature: the first count is the number BEFORE the start. SC2.",
        ],
        prompt="15 - 7. Start at the first number and count back.", split=4)


def i_do_2(prs):
    return G.count_slide(
        prs, "I Do: 24 - 6", "teacher", 24, 6, True, 15, 26,
        ["Start at 24. Ring it.", "Count back 6: 23, 22, 21.",
         "Keep going past 20: 20, 19, 18."],
        "24 - 6 = 18",
        G.answer_line("18") + [
            "SAY:",
            "- Twenty-four take away six. I start at twenty-four.",
            "- Twenty-three, twenty-two, twenty-one, twenty, nineteen, eighteen.",
            "- Careful past twenty: after twenty comes nineteen.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What comes before 20? 19, not 10.",
            "- Six fingers up? Stop.",
            "",
            "CHECK (mid-model): before click 3 - boards: what comes after 20 when we",
            "count back? Write it... Chin it... Show me. Expect: 19.",
            "",
            "CLICK 1 - 24 ringed.",
            "CLICK 2 - 23, 22, 21.",
            "CLICK 3 - 20, 19, 18.",
            "CLICK 4 - 24 - 6 = 18.",
            "",
            "TRAP: jumping from 20 to 10. Fix: say twenty, nineteen together on the",
            "track, child counts back again.",
            "EXTENSION: 34 - 6. What do you notice?",
            "HELP: the table number track, a finger for each jump.",
            "",
            "TEACHER NOTES:",
            "Second model past 20. SC2, SC3.",
        ],
        prompt="24 - 6. Count back past 20.")


# ======================================================================================
# CFU 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        return G.hops_picture(sl, 1.20, 4.10, 10.60, 7, 14, 13, 5, back=True)

    return G.hinge(
        prs, "13 - 5. Which count back is right?",
        "Four children counted back from 13 to take away 5. Which count is right?",
        ["12, 11, 10, 9, 8", "13, 12, 11, 10, 9", "14, 15, 16, 17, 18",
         "12, 11, 10, 9"],
        reveal, ("A: 12, 11, 10, 9, 8. So 13 - 5 = 8.", 4.85),
        "Saying the start number as the first count back",
        "B starts the count at 13, so it lands on 9 - one too many. 13 is in our "
        "head; the first count back is the number before, 12.",
        2, "I know it is A because ...", "A", "Bs",
        teacher=["Decision point 1. Under 80% means the We Do starts with fingers",
                 "held up for each count. C counts on (adds); D stops one early."])


def reteach_1(prs):
    def draw(sl):
        dots = G.array(sl, 1.40, 2.40, 1, 13, dot=0.62, gap=0.16, colour=BLUE)
        G.strike(sl, dots[0][-5:])
        textbox(sl, 1.30, 3.40, 10.60, 0.60,
                "Take one away and say the number left: 12, 11, 10, 9, 8.", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "13 - 5 = 8", size=28, h=0.70)

    return G.reteach(
        prs, "Take One Away at a Time",
        "13 counters in a line. Take away 5, one at a time.", draw,
        ["I take one counter away. How many now? 12.",
         "Another one: 11. Then 10, 9, 8. Five gone - 8 left."],
        ["Hands on: 13 counters per pair. Slide one away and say what is left.",
         "Try next on boards: 12 - 4. Expect 8."])


# ======================================================================================
# We Do - 16 - 8 (teacher starts), 21 - 4 (class leads)
# ======================================================================================

def we_do_1(prs):
    return G.count_slide(
        prs, "We Do: 16 - 8", "whiteboard", 16, 8, True, 7, 17,
        ["I start: 16 is in my head.", "You count back: 15, 14, 13, 12.",
         "Keep going: 11, 10, 9, 8."],
        "16 - 8 = 8",
        G.answer_line("16 - 8 = 8") + [
            "SAY:",
            "- I will do step 1. Sixteen is in my head.",
            "- You count back eight on your number track. Where do you land?",
            "  12 seconds. Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Teacher does step 1; students do the jumps on boards.",
            "- SCAN every board, back row first. 80%+ -> cold call one board: what",
            "  was your first count? Then: do you agree? Add one thing.",
            "  Less -> count back together on the board track, re-ask.",
            "",
            "STEM for the cold call: I know it is 8 because ...",
            "",
            "CLICK 1 - 15, 14, 13, 12.",
            "CLICK 2 - 11, 10, 9, 8.",
            "CLICK 3 - 16 - 8 = 8.",
            "",
            "TRAP: losing count of the jumps. Fix: a finger for each jump, child",
            "counts back again.",
            "EXTENSION: 16 - 8 is half of 16. Which double helps?",
            "HELP: 16 counters, take them away one at a time.",
            "",
            "TEACHER NOTES:",
            "Faded example: the teacher does the first step only. SC2.",
        ],
        prompt="16 - 8. I start, you finish.", first_click=False)


def we_do_2(prs):
    return G.count_slide(
        prs, "We Do: 21 - 4", "whiteboard", 21, 4, True, 14, 23,
        ["Start at 21.", "Count back: 20, 19.", "Keep going: 18, 17."],
        "21 - 4 = 17",
        G.answer_line("21 - 4 = 17") + [
            "SAY:",
            "- Your turn to do every step. Where do you start?",
            "- Count back four. Where do you land? 12 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Students lead; reveal each step after the boards are scanned.",
            "- SCAN back row first. 80%+ -> reveal. Less -> count back together on",
            "  the board track, re-ask.",
            "",
            "CLICK 1 - 21 ringed.",
            "CLICK 2 - 20, 19.",
            "CLICK 3 - 18, 17.",
            "CLICK 4 - 21 - 4 = 17.",
            "",
            "TRAP: 21, 20, 10 - dropping a ten. Fix: say twenty, nineteen together.",
            "EXTENSION: 25 - 7, the same way.",
            "HELP: child rings 21 on the track first.",
            "",
            "TEACHER NOTES:",
            "Fully faded. SC2, SC3.",
        ],
        prompt="21 - 4. You do every step.")


# ======================================================================================
# CFU 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        return G.hops_picture(sl, 1.20, 4.10, 10.60, 14, 23, 22, 6, back=True)

    return G.hinge(
        prs, "Leo's balloons",
        "Leo has 22 balloons. 6 pop. How many balloons are left?",
        ["28", "17", "16", "15"], reveal,
        ("C: start at 22, count back 6. 22 - 6 = 16.", 4.85),
        "Counting the 22 again",
        "B counts 22, 21, 20 ... and lands on 17: 22 is in our head, so the first "
        "count back is 21. A added (22 + 6); D counted back one too many.",
        3, "I know it is 16 because ...", "C", "Bs",
        teacher=["Decision point 2: before Your Turn. Under the bar: those boards",
                 "work with the teacher on the floor with counters first."])


def reteach_2(prs):
    def draw(sl):
        G.hops_picture(sl, 1.20, 4.00, 10.60, 14, 23, 22, 6, back=True)
        textbox(sl, 1.30, 2.30, 10.60, 0.60,
                "Finger on 22. Six jumps back: 21, 20, 19, 18, 17, 16.", size=20,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "22 - 6 = 16", size=28, h=0.70)

    return G.reteach(
        prs, "Finger on the Track",
        "22 - 6 on the number track.", draw,
        ["My finger starts ON 22. I do not count it.",
         "Every jump back, one finger goes up. Six fingers - stop. Where am I?"],
        ["Hands on: a 1-30 number track per child.",
         "Try next on boards: 20 - 5. Expect 15."])


# ======================================================================================
# You Do (Apply) - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    G.track_jumps(sl, x + 0.10, y + 0.45, w - 0.20, 10, 20, 10, 0, label_size=11)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "17 - 3", size=16, bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Start at 17: 16, 15, 14.", size=15, bold=True,
            color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "17 - 3 = 14", size=16, bold=True, color=GREEN)


YOU_DO_NOTES = [
    "ANSWER: (a) 7 (b) 11 (c) 7 (d) 18 (e) 17 (f) 18 (g) 21 (h) 25",
    "",
    "SAY:",
    "- Your turn, in your scrapbook. Start with the green Enabler.",
    "- Every question: start at the first number, count back, write where you",
    "  land.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose B in CFU 1.",
    "- Hands on: number tracks and counters on every table.",
    "- Enabling Scaffold: the tracks and dots drawn.",
    "- Feedback names the step: You said the number before first - that is why",
    "  you landed on the right answer.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 10 - 3 = 7  (b) 15 - 4 = 11  (c) 12 - 5 = 7.",
    "Core: (d) 23 - 5 = 18  (e) 21 - 4 = 17  (f) 26 - 8 = 18 birds.",
    "Extension: (g) 30 - 9 = 21  (h) 25 (25 - 6 = 19).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (d) answered 19: counted the 23 again.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Count Back",
        "First, start at the first number.   Next, count back.   Then, write where "
        "you land.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.85, q_size=19,
                     a_size=17, questions=[("10 - 3 = ?", "7"), ("15 - 4 = ?", "11"),
                                           ("12 - 5 = ?", "7")]),
        core=dict(label="Core", worked=_worked, ex_h=1.40, q_size=18, a_size=17,
                  questions=[("23 - 5 = ?", "18"), ("21 - 4 = ?", "17"),
                             ("26 birds. 8 fly away. How many are left?",
                              "18 birds")]),
        extension=dict(label="Extension", q_size=18, a_size=17, questions=[
            ("30 - 9 = ?", "21"), ("? - 6 = 19", "25"), ("34 - 7 = ?", "27")]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Subtraction: Counting Back",
    header_notes=[
        "SAY:",
        "- Last session we added by counting on. Today we take away.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 2 of 5. Counting back across a ten and past 20.",
        "",
        "PRIOR KNOWLEDGE: taking away from small collections (Foundation). If",
        "counting back feels new, that's okay: the re-teach slides use counters.",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: CFU 1 (the first count back), CFU 2 (a take-away story),",
        "Exit Ticket.",
    ],
    review_focus="Time: Half Past",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Half past times.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier in the term, then a two-item Do Now from",
        "Session 1.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Subtraction"),
    launch_title="Prior Knowledge: Apples on the Tree",
    launch_materials="Number tracks, counters",
    launch_notes=[
        "SAY:",
        "- For the I Do you need your whiteboard. Number tracks on the table.",
        "",
        "DO:",
        "- A 1-30 number track per child; the big track still on the board.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 2)),
    intention="We are learning to take away numbers to 30 by counting back.",
    criteria=["take away within 20 by counting back.",
              "start at the first number and count back past 10.",
              "take away within 30 and write the number sentence."],
    li_notes=G.li_notes("taking away within 20 (Foundation to Year 1, VC2M1N04)",
                        "counting back past 10 (VC2M1N04)",
                        "taking away to 30 with a number sentence (VC2M2N04)"),
    word_a="Count back",
    word_b="Take away",
    mini_a=mini_count_back,
    mini_b=mini_take_away,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_count_back,
    vocab_b=vocab_take_away,
    explore_title="Count Back to Take Away",
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Count Back",
                          "Scrapbooks, number tracks, counters",
                          ["Start at the first number.", "Count back.",
                           "Write where you land."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("28 ducks. 9 swim away. How many ducks are left?",
                    "Sam did 14 - 4. He counted 14, 13, 12, 11 and said 11. Find "
                    "his mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "how many ducks.", "find Sam's mistake and fix it.",
        "(1) 19 ducks: start at 28, count back 9. (2) Sam counted the 14 again: "
        "13, 12, 11, 10. 14 - 4 = 10.",
        "they start Session 3 on the floor with counters (take one at a time).",
        "Session 3's Do Now has the same mistake with new numbers - sit with them."),
    reflect_criteria=["I can take away within 20 by counting back.",
                      "I can start at the first number and count back past 10.",
                      "I can take away within 30 and write the number sentence."],
    reflect_question="Turn and tell: how do you count back to take away? What will "
                     "you do next time?",
    reflect_notes=G.reflect_notes("Next session: equal groups."),
)
